/**
 * Narration on slides: taking it off, and putting a recording in its place. A sound somebody
 * inserted is never touched (`isNarration` in slide-operations).
 *
 * @module editor/render/narration
 */
import type { MediaPptxElement, PptxElement, PptxSlide } from 'ooxml-core/pptx';

import { containsNarration, isNarration } from './slide-operations';

function removeNarration(elements: PptxElement[]): PptxElement[] {
	if (!containsNarration(elements)) return elements;
	return elements.flatMap((element) => {
		if (isNarration(element)) return [];
		if (element.type !== 'group' || !containsNarration(element.children)) return [element];
		const children = removeNarration(element.children);
		return children.length ? [{ ...element, children }] : [];
	});
}

/** Take the narration off one slide, or off all of them without `slideIndex`. */
export function clearNarrations(slides: readonly PptxSlide[], slideIndex?: number): PptxSlide[] {
	return slides.map((slide, index) =>
		(slideIndex !== undefined && slideIndex !== index) || !containsNarration(slide.elements)
			? slide
			: { ...slide, elements: removeNarration(slide.elements), isDirty: true },
	);
}

/** What was recorded while one slide was shown. */
export interface SlideNarration {
	/** How long the slide was shown, without the breaks, ms. */
	readonly shownMs: number;
	/** The recorded sound. Without one the slide gets its timing, or stays as it is when narrated. */
	readonly sound?:
		| { readonly dataUrl: string; readonly mimeType: string; readonly seconds: number }
		| undefined;
}

export interface NarrationObject {
	readonly canvasSize: { readonly width: number; readonly height: number };
	/** The name of the sound in the Selection Pane. */
	readonly name: string;
	/** The picture of the sound on the slide, a PNG as a data URL. */
	readonly icon?: string | undefined;
	makeId(): string;
}

/** The side of the icon, and its distance to the corner, as a share of the slide's height. */
const ICON_SIZE = 0.07;
const ICON_MARGIN = 0.02;

function narrationElement(
	{ dataUrl, mimeType, seconds }: NonNullable<SlideNarration['sound']>,
	{ canvasSize, name, icon, makeId }: NarrationObject,
): MediaPptxElement {
	const size = Math.round(canvasSize.height * ICON_SIZE);
	const margin = Math.round(canvasSize.height * ICON_MARGIN);
	return {
		id: makeId(),
		type: 'media',
		mediaType: 'audio',
		mediaData: dataUrl,
		mediaMimeType: mimeType,
		name,
		x: Math.round(canvasSize.width - size - margin),
		y: Math.round(canvasSize.height - size - margin),
		width: size,
		height: size,
		isNarration: true,
		startMode: 'auto',
		hideWhenNotPlaying: true,
		metadata: { duration: seconds },
		...(icon && { posterFrameData: icon }),
	};
}

/**
 * Put recordings on their slides, named by slide id: each takes the place of the narration the
 * slide had, and the slide goes on by itself after the time it was shown. A slide that is gone by
 * now is left out; `slides` stay as they are.
 */
export function applyNarrations(
	slides: readonly PptxSlide[],
	recorded: ReadonlyMap<string, SlideNarration>,
	object: NarrationObject,
): PptxSlide[] {
	return slides.map((slide) => {
		const narration = recorded.get(slide.id);
		if (!narration) return slide;
		const { sound, shownMs } = narration;
		if (!sound && containsNarration(slide.elements)) return slide;
		return {
			...slide,
			...(sound && {
				elements: [...removeNarration(slide.elements), narrationElement(sound, object)],
			}),
			transition: {
				...slide.transition,
				type: slide.transition?.type ?? 'none',
				advanceAfterMs: Math.round(Math.max(shownMs, (sound?.seconds ?? 0) * 1000)),
			},
			isDirty: true,
		};
	});
}
