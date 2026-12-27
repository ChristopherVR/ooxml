// Wrap Text > Edit Wrap Points, as Word does it: the outline text follows, drawn over the picture or
// shape. A corner is dragged, a drag of the line between two adds one, and Ctrl+click removes one.
// Each corner is a button: arrow keys move it, Insert adds one after it, Delete removes it. Every
// change is written at once, as one undo step; Escape, Enter or a press elsewhere ends the mode.
import {
	setDrawingWrap,
	type DrawingTransform,
	type InlineImage,
	type PicturePlacement,
} from 'ooxml-core/docx';
import { drawingField } from 'ooxml-core/docx/ui';
import { interpolate } from 'ooxml-core/i18n';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
import { refusesDrawingChange } from './drawing-refusal';
import type { EditorCore } from './editor-core';
import { focusView } from './focus-view';
import { translate, type EditorLocale } from './localization';
import { wrapPointStrings } from './locales/wrap-points';
import { drawnPictures, nudgeOf, parsePlacement, shapeSpecOf } from './print-float-locate';
import css from './styles/wrap-points.css?raw';
import {
	addWrapPoint,
	moveWrapPoint,
	nearestWrapLine,
	pointAt,
	removeWrapPoint,
	shownPoints,
	withWrapPoints,
	wrapPointsOf,
	type WrapPoint,
} from './wrap-points';

interface WrapPointsHost {
	view: EditorView;
	/** The drawing, which already has a Tight or Through wrap. */
	pos: number;
	/** The Print Layout pages, when they draw it; a story that is open on its page draws its own. */
	pages: HTMLElement | undefined;
	/** The scrolled area the document is in, which the outline stays inside. */
	canvas: HTMLElement | undefined;
	locale: EditorLocale;
	change(pos: number, placement: PicturePlacement): void;
}

const SVG = 'http://www.w3.org/2000/svg';
let active: (() => void) | undefined;

/** Ends Edit Wrap Points; what was changed is already in the document. */
export function endWrapPoints(): void {
	active?.();
}

/** More corners than any outline Word draws; each one is a button here. */
const MAX_POINTS = 1000;
/** The two wrappings whose text follows the outline. */
const FOLLOWS = /^t(ight|hrough)$/;
const followsPoints = (node: ProseMirrorNode | null | undefined): node is ProseMirrorNode => {
	const placement = node?.type.name === 'image' && parsePlacement(node.attrs.placement);
	return (
		!!placement &&
		FOLLOWS.test(placement.wrap) &&
		!((placement.wrapPolygon?.vertices.length ?? 0) > MAX_POINTS)
	);
};

/** Edit Wrap Points: any other wrapping than Tight or Through becomes Tight first, as in Word. */
export function editWrapPoints(
	core: EditorCore,
	view: EditorView,
	pos: number,
	image: InlineImage,
	change: WrapPointsHost['change'],
): void {
	if (refusesDrawingChange(view, pos, core.model.protection, core.locale)) return;
	if (!FOLLOWS.test(image.placement?.wrap ?? '')) {
		const { placement } = setDrawingWrap(image, 'tight');
		if (placement) change(pos, placement);
	}
	startWrapPoints({
		view,
		pos,
		pages:
			core.pages.viewMode === 'print' && view === core.view
				? core.shell.printLayout?.element
				: undefined,
		canvas: core.shell.canvas,
		locale: core.locale,
		change,
	});
}

/** Shows the wrap points of the drawing at `host.pos`; none when it is not on the screen or has too many. */
function startWrapPoints(host: WrapPointsHost): void {
	endWrapPoints();
	const { view, pages, canvas, locale } = host;
	let { pos } = host;
	let node = view.state.doc.nodeAt(pos);
	/** The drawing as it is shown now; a page draws it again after each change. */
	const drawn = (): HTMLElement | undefined => {
		const element = pages ? drawnPictures(pages, view.state.doc, pos)[0] : view.nodeDOM(pos);
		return element instanceof HTMLElement ? element : undefined;
	};
	const root = view.dom.getRootNode();
	const framed = pages ?? view.dom.closest<HTMLElement>('.dve-print-pages');
	if (!followsPoints(node) || !drawn()) return;
	const doc = view.dom.ownerDocument;
	const place = { xPx: 0, yPx: 0, widthPx: 1, heightPx: 1 };
	let zoom = 1;
	let turn: DrawingTransform = {};
	let points: WrapPoint[] = [];
	let dragging = false;

	const overlay = doc.createElement('div');
	overlay.className = 'dve-wrap-points';
	overlay.setAttribute('role', 'group');
	overlay.setAttribute('aria-label', translate(locale, 'Edit Wrap Points'));
	const style = doc.createElement('style');
	style.textContent = css;
	const help = doc.createElement('span');
	help.className = 'dve-wrap-help';
	help.id = 'dve-wrap-help';
	help.textContent = wrapPointStrings.help[locale];
	const svg = doc.createElementNS(SVG, 'svg');
	svg.setAttribute('aria-hidden', 'true');
	const lines = ['halo', 'line', 'hit'].map((name) => {
		const line = doc.createElementNS(SVG, 'polygon');
		line.setAttribute('class', `dve-wrap-${name}`);
		svg.append(line);
		return line;
	});
	overlay.append(style, help, svg);
	const corners: HTMLButtonElement[] = [];

	const read = () => {
		if (!node) return;
		turn = shapeSpecOf(node) ?? drawingField(node.attrs, 'transform') ?? {};
		points = wrapPointsOf(parsePlacement(node.attrs.placement));
	};
	const draw = () => {
		while (corners.length > points.length) corners.pop()!.remove();
		while (corners.length < points.length) corners.push(corner(corners.length));
		const at = shownPoints(place, points, turn);
		for (const line of lines)
			line.setAttribute('points', at.map(({ x, y }) => `${x},${y}`).join(' '));
		corners.forEach((button, index) => {
			button.style.left = `${at[index]!.x}px`;
			button.style.top = `${at[index]!.y}px`;
			const values = { index: index + 1, count: points.length };
			button.setAttribute('aria-label', interpolate(wrapPointStrings.point[locale], values));
		});
	};
	const layout = () => {
		const element = drawn();
		overlay.style.visibility = element ? '' : 'hidden';
		if (!element) return;
		const sheet = element.closest<HTMLElement>('.dve-print-page') ?? element;
		zoom = sheet.getBoundingClientRect().width / (sheet.offsetWidth || 1) || 1;
		const area = (canvas ?? doc.documentElement).getBoundingClientRect();
		Object.assign(overlay.style, {
			left: `${area.left}px`,
			top: `${area.top}px`,
			width: `${area.width}px`,
			height: `${area.height}px`,
		});
		// The box before it is turned, about the same centre.
		const box = element.getBoundingClientRect();
		place.widthPx = (element.offsetWidth || 1) * zoom;
		place.heightPx = (element.offsetHeight || 1) * zoom;
		place.xPx = box.left + (box.width - place.widthPx) / 2 - area.left;
		place.yPx = box.top + (box.height - place.heightPx) / 2 - area.top;
		draw();
	};
	/** What the document has now, after a change of this or another person; ends without the drawing. */
	const adopt = () => {
		if (view.isDestroyed) return end();
		if (!followsPoints(view.state.doc.nodeAt(pos)))
			view.state.doc.descendants((item, itemPos) => {
				if (item === node) pos = itemPos;
				return item !== node;
			});
		const current = view.state.doc.nodeAt(pos);
		if (!followsPoints(current)) return end();
		if (current !== node) {
			node = current;
			if (!dragging) read();
		}
		layout();
	};
	const write = (next: WrapPoint[]) => {
		const placement = node && parsePlacement(node.attrs.placement);
		if (!placement || view.isDestroyed || !view.editable) return;
		host.change(pos, withWrapPoints(placement, next));
		// A change that was refused leaves the points as the document has them.
		read();
		adopt();
	};

	const at = ({ clientX, clientY }: PointerEvent): WrapPoint => {
		const area = overlay.getBoundingClientRect();
		return pointAt(place, { x: clientX - area.left, y: clientY - area.top }, turn);
	};
	/** Drags the corner `index` of `from`; without a move, nothing is written. */
	const drag = (event: PointerEvent, from: WrapPoint[], index: number) => {
		const start = at(event);
		const grabbed = from[index]!;
		let moved = false;
		dragging = true;
		const move = (moveEvent: PointerEvent) => {
			const to = at(moveEvent);
			const by = { x: to.x - start.x, y: to.y - start.y };
			if (!moved && Math.hypot(by.x * place.widthPx, by.y * place.heightPx) < 3) return;
			moved = true;
			points = moveWrapPoint(from, index, { x: grabbed.x + by.x, y: grabbed.y + by.y });
			draw();
		};
		const stop = (stopEvent: PointerEvent) => {
			doc.removeEventListener('pointermove', move);
			doc.removeEventListener('pointerup', stop);
			doc.removeEventListener('pointercancel', stop);
			dragging = false;
			if (active !== end) return;
			if (moved && stopEvent.type === 'pointerup') write(points);
			else {
				read();
				draw();
			}
			corners[index]?.focus();
		};
		doc.addEventListener('pointermove', move);
		doc.addEventListener('pointerup', stop);
		doc.addEventListener('pointercancel', stop);
	};
	const remove = (index: number) => {
		if (points.length > 3) write(removeWrapPoint(points, index));
		corners[Math.min(index, corners.length - 1)]?.focus();
	};
	function corner(index: number): HTMLButtonElement {
		const button = doc.createElement('button');
		button.type = 'button';
		button.className = 'dve-wrap-point';
		button.setAttribute('aria-describedby', help.id);
		button.addEventListener('pointerdown', (event) => {
			if (event.button !== 0) return;
			event.preventDefault();
			button.focus();
			if (event.ctrlKey || event.metaKey) remove(index);
			else drag(event, points, index);
		});
		overlay.append(button);
		return button;
	}
	lines[2]!.addEventListener('pointerdown', (event) => {
		if (event.button !== 0) return;
		event.preventDefault();
		const press = at(event);
		const line = nearestWrapLine(points, press, place);
		const next = addWrapPoint(points, line, press);
		if (event.ctrlKey || event.metaKey) {
			write(next);
			corners[line + 1]?.focus();
		} else drag(event, next, line + 1);
	});

	overlay.addEventListener('keydown', (event) => {
		const index = corners.indexOf(event.target as HTMLButtonElement);
		if (index < 0 || event.isComposing) return;
		const { key } = event;
		const move = nudgeOf(event);
		event.stopPropagation();
		if (key === 'Escape' || key === 'Enter') {
			event.preventDefault();
			end();
		} else if (key === 'Tab') {
			event.preventDefault();
			const next = index + (event.shiftKey ? -1 : 1);
			corners[(next + corners.length) % corners.length]!.focus();
		} else if (move) {
			event.preventDefault();
			const { x, y } = shownPoints(place, points, turn)[index]!;
			const to = { x: x + move[0] * zoom, y: y + move[1] * zoom };
			write(moveWrapPoint(points, index, pointAt(place, to, turn)));
			corners[index]?.focus();
		} else if (key === 'Insert') {
			event.preventDefault();
			write(addWrapPoint(points, index));
			corners[index + 1]?.focus();
		} else if (key === 'Delete' || key === 'Backspace') {
			event.preventDefault();
			remove(index);
		} else if ((event.ctrlKey || event.metaKey) && /^[yz]$/i.test(key)) {
			// Undo and Redo of the document.
			event.preventDefault();
			view.someProp('handleKeyDown', (handle) => handle(view, event));
			adopt();
			corners[Math.min(index, corners.length - 1)]?.focus();
		}
	});
	const outside = (event: PointerEvent) => {
		if (!event.composedPath().includes(overlay)) end();
	};
	const changed = new MutationObserver(adopt);
	const end = () => {
		if (active !== end) return;
		active = undefined;
		changed.disconnect();
		overlay.remove();
		framed?.classList.remove('dve-print-cropping');
		doc.removeEventListener('pointerdown', outside, true);
		doc.defaultView?.removeEventListener('scroll', layout, true);
		doc.defaultView?.removeEventListener('resize', layout);
		if (!view.isDestroyed) focusView(view);
	};
	active = end;
	// Inside the editor's shadow root, and beside the document, so that no ancestor clips it.
	(root instanceof ShadowRoot ? root : doc.body).append(overlay);
	// The frame with the size handles makes room, as it does for the crop handles.
	framed?.classList.add('dve-print-cropping');
	changed.observe(pages ?? view.dom, {
		childList: true,
		subtree: true,
		attributes: true,
		attributeFilter: ['style', 'data-render-version'],
	});
	doc.addEventListener('pointerdown', outside, true);
	doc.defaultView?.addEventListener('scroll', layout, true);
	doc.defaultView?.addEventListener('resize', layout);
	read();
	layout();
	corners[0]?.focus();
}
