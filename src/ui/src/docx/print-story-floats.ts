// Floating drawings of a header or footer that is open on its Print Layout page are moved, sized and
// nudged as those of the text are (`print-float-selection.ts`). Loaded when one opens.
import { closeHistory } from 'prosemirror-history';
import { NodeSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { FloatBox, FloatHandle } from './print-float-geometry';
import {
	isFloat,
	isShapeFloat,
	nudgeOf,
	parsePlacement,
	place,
	shapeSpecOf,
} from './print-float-locate';
import type { STORY_FLOAT_TOOLS } from './print-float-selection';
import { storyFloatGeometry, type FloatGeometry } from './story-float-geometry';

const DRAWING = ':is(.dve-picture, .dve-shape):is([class*="dve-float-"])';

/** Shows a drawing at `box` while it is dragged, without a change of the document. */
function preview(element: HTMLElement, from: FloatBox, box: FloatBox | undefined): void {
	element.style.transformOrigin = box ? '0 0' : '';
	element.style.transform = box
		? `translate(${box.x - from.x}px, ${box.y - from.y}px) scale(${box.width / from.width}, ${box.height / from.height})`
		: '';
}

/**
 * `story` is the editor's element on the page; returns what detaches this again. `tools` are those
 * of the floats of the text, which the pages have loaded: importing them here would split them off.
 */
export function attachPrintStoryFloats(
	story: HTMLElement,
	view: EditorView,
	tools: typeof STORY_FLOAT_TOOLS,
): () => void {
	const {
		drawingRotation,
		floatFrame,
		mountWordArtHandles,
		moveBox,
		placementAt,
		selectDrawing,
		trackFloatDrag,
	} = tools;
	const controller = new AbortController();
	const { signal } = controller;
	const drawn: HTMLElement[] = [];
	let frame: HTMLElement | undefined;

	const selected = () => {
		const { selection } = view.state;
		return selection instanceof NodeSelection && isFloat(selection.node) ? selection : undefined;
	};
	/** A drawing whose outline or fill is not modelled is selected but not rewritten. */
	const movable = () => {
		const node = selected()?.node;
		return node && view.editable && (!isShapeFloat(node) || shapeSpecOf(node)?.editable)
			? node
			: undefined;
	};

	const draw = () => {
		for (const element of drawn.splice(0)) element.remove();
		frame = undefined;
		const pos = selected()?.from;
		const geometry = pos === undefined ? undefined : storyFloatGeometry(view, pos);
		const node = movable();
		if (!geometry || !node) return;
		const rotation = drawingRotation(node);
		frame = floatFrame(geometry.box, rotation);
		drawn.push(frame);
		geometry.sheet.append(frame);
		if (rotation) return;
		const adjust = document.createElement('div');
		adjust.className = 'dve-word-art-adjust';
		place(adjust, geometry.box);
		drawn.push(adjust);
		geometry.sheet.append(adjust);
		mountWordArtHandles(view, adjust);
	};

	const commit = (pos: number, box: FloatBox, { origins }: FloatGeometry) => {
		const node = view.state.doc.nodeAt(pos);
		if (view.isDestroyed || !view.editable || !node || !isFloat(node)) return;
		const tr = view.state.tr.setNodeMarkup(pos, undefined, {
			...node.attrs,
			widthPx: Math.round(box.width),
			heightPx: Math.round(box.height),
			placement: JSON.stringify(placementAt(parsePlacement(node.attrs.placement), box, origins)),
		});
		view.dispatch(closeHistory(tr.setSelection(NodeSelection.create(tr.doc, pos))));
	};

	const press = (event: PointerEvent) => {
		if (event.button !== 0 || !(event.target instanceof Element)) return;
		const grip = frame?.contains(event.target)
			? event.target.closest<HTMLElement>('[data-float-handle]')
			: null;
		const drawing = grip ? null : event.target.closest<HTMLElement>(DRAWING);
		if (!grip && !(drawing && view.dom.contains(drawing))) return;
		if (event.ctrlKey || event.metaKey || event.shiftKey) return;
		if (drawing) {
			const pos = view.posAtDOM(drawing, 0);
			const node = view.state.doc.nodeAt(pos);
			if (!node || !isFloat(node)) return;
			// A second press on a shape places the caret in its text.
			if (isShapeFloat(node) && selected()?.from === pos) return;
			selectDrawing(view, pos, false);
			view.focus();
		}
		const pos = selected()?.from;
		const node = movable();
		const geometry = pos === undefined ? undefined : storyFloatGeometry(view, pos);
		const element = pos === undefined ? undefined : view.nodeDOM(pos);
		if (!node || pos === undefined || !geometry || !(element instanceof HTMLElement)) return;
		event.preventDefault();
		event.stopImmediatePropagation();
		draw();
		trackFloatDrag(event, {
			scale: geometry.sheet.getBoundingClientRect().width / geometry.sheet.offsetWidth || 1,
			start: geometry.box,
			handle: grip?.dataset.floatHandle as FloatHandle | undefined,
			rotation: drawingRotation(node),
			lockAspect: !isShapeFloat(node) && !node.attrs.unsupported,
			show(box) {
				preview(element, geometry.box, box);
				if (frame) place(frame, box);
			},
			done(box) {
				preview(element, geometry.box, undefined);
				if (box) commit(pos, box, geometry);
			},
		});
	};
	// The frame is beside the story on its page, so its handles are reached from there.
	const sheet = story.closest<HTMLElement>('.dve-print-page') ?? story;
	sheet.addEventListener('pointerdown', press, { capture: true, signal });

	story.addEventListener(
		'keydown',
		(event) => {
			const move = event.isComposing ? undefined : nudgeOf(event);
			const pos = selected()?.from;
			const geometry =
				move && pos !== undefined && movable() ? storyFloatGeometry(view, pos) : undefined;
			if (!move || !geometry || pos === undefined) return;
			event.preventDefault();
			event.stopImmediatePropagation();
			commit(pos, moveBox(geometry.box, move[0], move[1]), geometry);
		},
		{ capture: true, signal },
	);

	// The story's content, its selection and what its drawings are placed by all show in its DOM.
	let waiting = 0;
	const changed = new MutationObserver(() => {
		waiting ||= requestAnimationFrame(() => {
			waiting = 0;
			if (!view.isDestroyed) draw();
		});
	});
	changed.observe(story, {
		childList: true,
		subtree: true,
		characterData: true,
		attributes: true,
		attributeFilter: ['class', 'width', 'height'],
	});
	draw();
	return () => {
		controller.abort();
		changed.disconnect();
		cancelAnimationFrame(waiting);
		for (const element of drawn.splice(0)) element.remove();
	};
}
