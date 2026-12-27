/**
 * A Cameo (the live camera on a slide) and a clip recorded from the camera take each other's place:
 * the same spot in the stack, frame, shape and style, and the same animations.
 *
 * @module editor/render/cameo-clip
 */
import type { ImagePptxElement, MediaPptxElement, PptxElement, PptxSlide } from 'ooxml-core/pptx';

import { isCameraClip, removeCameraClips } from './slide-operations';

type Cameo = ImagePptxElement | Extract<PptxElement, { type: 'picture' }>;

export function isCameo(element: PptxElement): element is Cameo {
	return (element.type === 'image' || element.type === 'picture') && element.liveFeed === true;
}

export function findCameo(elements: readonly PptxElement[]): Cameo | undefined {
	for (const element of elements) {
		if (isCameo(element)) return element;
		const inside = element.type === 'group' ? findCameo(element.children) : undefined;
		if (inside) return inside;
	}
	return undefined;
}

/** What stays of an object when the other kind takes its place. */
function placeOf(element: Cameo | MediaPptxElement) {
	const { x, y, width, height, rotation, flipHorizontal, flipVertical } = element;
	const cropShape = element.type === 'media' ? undefined : element.cropShape;
	// Neither kind can take the points of a free-form frame from the other.
	const shapeType = element.shapeType === 'custom' ? 'rect' : (element.shapeType ?? cropShape);
	return {
		...{ x, y, width, height, rotation, flipHorizontal, flipVertical },
		opacity: element.opacity,
		shapeType: shapeType ?? 'rect',
		shapeAdjustments: element.shapeAdjustments,
		shapeStyle: element.shapeStyle,
	};
}

/**
 * Replace the first object that `make` answers for, in groups too. The new object has an id of its
 * own, so that nothing the file says of the old one (such as when a clip plays) is taken for it, and
 * gets the animations of the old one.
 */
function replaceFirst(
	slide: PptxSlide,
	make: (element: PptxElement) => PptxElement | undefined,
): PptxSlide | undefined {
	let ids: readonly [string, string] | undefined;
	const walk = (elements: PptxElement[]): PptxElement[] =>
		elements.map((element) => {
			if (ids) return element;
			const made = make(element);
			if (made) ids = [element.id, made.id];
			if (made || element.type !== 'group') return made ?? element;
			const children = walk(element.children);
			return ids ? { ...element, children } : element;
		});
	const elements = walk(slide.elements);
	if (!ids) return undefined;
	const [from, to] = ids;
	return {
		...slide,
		elements,
		...(slide.animations && {
			animations: slide.animations.map((animation) => ({
				...animation,
				...(animation.elementId === from && { elementId: to }),
				...(animation.triggerShapeId === from && { triggerShapeId: to }),
			})),
		}),
		...(slide.nativeAnimations && {
			nativeAnimations: slide.nativeAnimations.map((animation) => ({
				...animation,
				...(animation.targetId === from && { targetId: to }),
				...(animation.triggerShapeId === from && { triggerShapeId: to }),
			})),
		}),
		isDirty: true,
	};
}

/** The slide with `clip` in the place of its Cameo; `undefined` when it has none. */
export function clipInCameo(slide: PptxSlide, clip: MediaPptxElement): PptxSlide | undefined {
	return replaceFirst(slide, (element) =>
		isCameo(element)
			? { ...clip, ...placeOf(element), startMode: 'auto', autoPlay: true }
			: undefined,
	);
}

/**
 * Take the camera clips off a slide. The first one turns into a Cameo where it lies, made by
 * `cameo`, unless the slide has a Cameo already.
 */
export function clipsToCameo(
	slide: PptxSlide,
	cameo: (clip: MediaPptxElement) => ImagePptxElement,
): PptxSlide {
	const placed = findCameo(slide.elements)
		? undefined
		: replaceFirst(slide, (element) =>
				isCameraClip(element)
					? { ...cameo(element), cropShape: 'none', ...placeOf(element) }
					: undefined,
			);
	const { elements } = placed ?? slide;
	return { ...(placed ?? slide), elements: removeCameraClips(elements), isDirty: true };
}
