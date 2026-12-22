/**
 * Save-side animation shape-id assignment.
 *
 * The inverse of `animation-target-reconcile`. Editor animations key their
 * target by the positional `element.id` the loader assigns (see that module for
 * why the two id spaces differ). To emit a file real PowerPoint can bind, the
 * serialized `p:spTgt/@spid` (and the app's own `pptx:editorMeta`) must instead
 * reference the target shape's native OOXML `p:cNvPr/@id`.
 *
 * This module maps each editor animation's `element.id` reference back to the
 * target element's `shapeId` (its cNvPr id), minting a fresh unique id for
 * SDK-created elements that never carried one, and returns a remapped animation
 * list whose `elementId` / `triggerShapeId` are the native cNvPr ids. On the
 * next load, `reconcileAnimationTargets` maps them back to positional element
 * ids, so the round trip is symmetric.
 *
 * @module services/animation-shape-id-assign
 */
import type { PptxElement, PptxElementAnimation, XmlObject } from '../types';
import { hasTextProperties } from '../types';
import { ensureArray } from './native-animation-helpers';
import { createShapeIdResolver } from './shape-id-resolver';

/**
 * Remap a slide's editor animations so their shape references use native cNvPr
 * ids. Mutates `element.shapeId` for elements that need a freshly minted id.
 *
 * @param elements - The slide's elements (group children are traversed).
 * @param animations - Editor animations keyed by positional `element.id`.
 * @param reservedMaxId - Largest cNvPr id already reserved elsewhere in the
 *        slide's shape tree (e.g. the implicit `<p:spTree>` group's own
 *        `p:cNvPr/@id`, conventionally `1`). Freshly minted ids start above both
 *        this and any existing element `shapeId`, so a minted id can never
 *        collide with a reserved id and survive the save-side id validator.
 * @returns A new animation array with `elementId` / `triggerShapeId` rewritten
 *          to native cNvPr ids. An effect of (or started by) an element that is
 *          no longer on the slide is left out: its runtime id is not a legal
 *          `@spid`, and on the next load it would name whichever element took
 *          that position. A build by paragraph on an element without text
 *          becomes one effect on the whole element.
 */
export function remapEditorAnimationsToShapeIds(
	elements: readonly PptxElement[],
	animations: readonly PptxElementAnimation[],
	reservedMaxId: number = 0,
): PptxElementAnimation[] {
	const resolve = createShapeIdResolver(elements, reservedMaxId);

	const plain = new Set<string>();
	const visit = (element: PptxElement): void => {
		if (!hasTextProperties(element)) plain.add(element.id);
		if (element.type === 'group') element.children.forEach(visit);
	};
	elements.forEach(visit);
	const gone = (id: string | undefined): boolean =>
		id !== undefined && !/^\d+$/u.test(id) && resolve(id) === undefined;

	return animations.flatMap((anim) => {
		if (gone(anim.elementId) || gone(anim.triggerShapeId)) return [];
		const wholeOnly = plain.has(anim.elementId) && anim.sequence !== undefined;
		const resolvedElement = resolve(anim.elementId);
		const resolvedTrigger =
			anim.triggerShapeId !== undefined ? resolve(anim.triggerShapeId) : undefined;
		if (resolvedElement === undefined && resolvedTrigger === undefined) {
			return [anim];
		}
		return [
			{
				...anim,
				...(wholeOnly && { sequence: 'asOne' as const }),
				elementId: resolvedElement ?? anim.elementId,
				triggerShapeId: resolvedTrigger ?? anim.triggerShapeId,
			},
		];
	});
}

/** Drop the `p:bldP` entries of `timing` whose shape is no longer on the slide, in place. */
export function pruneBuildsOfRemovedShapes(
	timing: XmlObject | undefined,
	elements: readonly PptxElement[],
): void {
	const list = timing?.['p:bldLst'] as XmlObject | undefined;
	if (!timing || !list || typeof list !== 'object') return;
	const ids = new Set<string>();
	const visit = (element: PptxElement): void => {
		if (element.shapeId !== undefined) ids.add(element.shapeId);
		if (element.type === 'group') element.children.forEach(visit);
	};
	elements.forEach(visit);
	const builds = ensureArray(list['p:bldP']);
	const kept = builds.filter((build) => ids.has(String(build['@_spid'])));
	if (kept.length === builds.length) return;
	if (kept.length > 0) list['p:bldP'] = kept.length === 1 ? kept[0] : kept;
	else delete list['p:bldP'];
	if (Object.keys(list).length === 0) delete timing['p:bldLst'];
}
