/**
 * The slides of the open deck as the host of a viewer gets them, and back.
 *
 * In a shared deck the editor marks a slide whose layout nobody in the room described: the layout of
 * this file with the same path stands in for it (`collaboration-layout-names.ts`). Undo, copies and a
 * save need the mark. To a host it would be an internal name where a path belongs, and two people
 * with the same file could see different ones, so a host gets the path of the layout that is shown.
 *
 * A slide whose layout is described but not here yet keeps its name from the room, which is no path:
 * no layout of this file is shown for it.
 *
 * @module render/host-slides
 */
import type { PptxSlide } from 'ooxml-core/pptx';
import { readRoomLayoutName } from 'ooxml-core/pptx/editor/render/collaboration-layout-names';

/** What a host was given for a slide or a list, so that an unchanged one stays the same object. */
const given = new WeakMap<object, object>();

/** `next`, or what the host has for `source` already when that says the same. */
function keep<T extends object>(source: T, next: T): T {
	const before = given.get(source) as T | undefined;
	const keys = Object.keys(next) as (keyof T)[];
	if (
		before &&
		Object.keys(before).length === keys.length &&
		keys.every((key) => before[key] === next[key])
	) {
		return before;
	}
	given.set(source, next);
	return next;
}

/** The path of the layout of this file that stands in for the one of the room, if one does. */
const standInPath = ({ layoutPath }: PptxSlide): string | undefined => {
	const name = readRoomLayoutName(layoutPath);
	return name?.isUntold ? name.path : undefined;
};

/** `slide` for a host. */
export function hostSlide<Slide extends PptxSlide | undefined>(slide: Slide): Slide {
	const layoutPath = slide && standInPath(slide);
	return slide && layoutPath !== undefined ? keep(slide, { ...slide, layoutPath }) : slide;
}

/** The slides for a host: the same array when none of them is marked. */
export function hostSlides(slides: readonly PptxSlide[]): readonly PptxSlide[] {
	return slides.some((slide) => standInPath(slide) !== undefined)
		? keep(slides, slides.map(hostSlide))
		: slides;
}

/**
 * What `edit`, of a host, makes of `slides`. The marks it did not see are put back on the slides it
 * kept and on the copies it made, unless it gave them another layout.
 */
export function editHostSlides(
	slides: PptxSlide[],
	edit: (slides: PptxSlide[]) => PptxSlide[],
): PptxSlide[] {
	const marks = new Map<string, string>();
	const before = new Map(slides.map(({ id, layoutPath }) => [id, layoutPath]));
	for (const slide of slides) {
		const path = standInPath(slide);
		if (path !== undefined) {
			marks.set(path, slide.layoutPath!);
		}
	}
	if (marks.size === 0) {
		return edit(slides);
	}
	return edit(slides.map(hostSlide)).map((slide) => {
		const mark = slide.layoutPath === undefined ? undefined : marks.get(slide.layoutPath);
		// It was on that layout of this file before, and not for want of another.
		const isOwn = before.get(slide.id) === slide.layoutPath;
		return mark === undefined || isOwn ? slide : { ...slide, layoutPath: mark };
	});
}
