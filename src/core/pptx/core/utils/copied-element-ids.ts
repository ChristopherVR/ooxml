/**
 * New ids for copied elements, and the references that have to follow them.
 *
 * An element has two ids: `id`, which the editor finds it by, and `shapeId`, its `p:cNvPr/@id` in
 * the file. Effects and connectors name either. A copy that kept the native one took over the
 * original's effects and connectors when a save told the two apart.
 *
 * @module utils/copied-element-ids
 */
import type { PptxElement, PptxElementAnimation, PptxNativeAnimation, PptxSlide } from '../types';
import { isTemplateElementId } from './group-ops';

function visitElements(
	elements: readonly PptxElement[],
	visit: (element: PptxElement) => void,
): void {
	for (const element of elements) {
		visit(element);
		if (element.type === 'group') visitElements(element.children, visit);
	}
}

/** Point the connectors among `elements` at the copies of the shapes they are attached to. */
function followConnections(
	elements: readonly PptxElement[],
	idOf: (id: string) => string | undefined,
): void {
	visitElements(elements, (element) => {
		if (element.type !== 'connector') return;
		const { connectorStartConnection: start, connectorEndConnection: end } =
			element.shapeStyle ?? {};
		for (const point of [start, end]) {
			if (point?.shapeId) point.shapeId = idOf(point.shapeId) ?? point.shapeId;
		}
	});
}

/**
 * Give `copies`, elements that were just cloned together, ids of their own, the members of groups
 * included. Each copy is a new shape in the file too, which the next save numbers. Their connectors
 * follow the shapes that were copied with them and stay on the ones that were not. Changes the
 * copies in place; `mintId` also gets the id of the original that the copy was made of.
 */
export function renewCopiedElementIds(
	copies: readonly PptxElement[],
	mintId: (element: PptxElement, originalId: string) => string,
): void {
	const ids = new Map<string, string>();
	const nativeIds = new Map<string, string>();
	for (const copy of copies) {
		const originalId = copy.id;
		visitElements([copy], (element) => {
			const id = mintId(element, originalId);
			ids.set(element.id, id);
			if (element.shapeId !== undefined) nativeIds.set(element.shapeId, id);
			element.id = id;
			delete element.shapeId;
		});
	}
	followConnections(copies, (id) => ids.get(id) ?? nativeIds.get(id));
}

/**
 * Give the elements of `slide`, a slide that was just cloned, ids of their own, and point its
 * effects and connectors at them. The native ids stay: they only have to differ within a slide, and
 * the slide's timing names them. Shapes shown from the layout or master are the same on every slide.
 */
export function renewCopiedSlideIds(
	slide: PptxSlide,
	mintId: (element: PptxElement) => string,
): void {
	const ids = new Map<string, string>();
	const own = slide.elements.filter((element) => !isTemplateElementId(element.id));
	visitElements(own, (element) => {
		const id = mintId(element);
		ids.set(element.id, id);
		element.id = id;
	});
	const idOf = (id: string): string => ids.get(id) ?? id;
	followConnections(own, idOf);
	const renameTargets = (animation: PptxElementAnimation | PptxNativeAnimation): void => {
		if (animation.triggerShapeId !== undefined)
			animation.triggerShapeId = idOf(animation.triggerShapeId);
	};
	for (const animation of slide.animations ?? []) {
		animation.elementId = idOf(animation.elementId);
		renameTargets(animation);
	}
	for (const animation of slide.nativeAnimations ?? []) {
		if (animation.targetId !== undefined) animation.targetId = idOf(animation.targetId);
		renameTargets(animation);
		for (const { bookmarkTarget } of animation.startConditions ?? []) {
			if (bookmarkTarget) bookmarkTarget.shapeId = idOf(bookmarkTarget.shapeId);
		}
	}
	for (const anchor of slide.animationTimelineAnchors ?? []) {
		anchor.targetIds = anchor.targetIds.map(idOf);
	}
}
