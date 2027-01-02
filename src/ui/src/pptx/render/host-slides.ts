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
const standInPath = ({ layoutPath }: Pick<PptxSlide, 'layoutPath'>): string | undefined => {
	const name = readRoomLayoutName(layoutPath);
	return name?.isUntold ? name.path : undefined;
};

/** The path a host sees for it. */
const pathFor = (slide: PptxSlide): string | undefined => standInPath(slide) ?? slide.layoutPath;

/** `slide` for a host. */
export function hostSlide<Slide extends PptxSlide | undefined>(slide: Slide): Slide {
	const layoutPath = slide && standInPath(slide);
	return slide && layoutPath !== undefined ? keep(slide, { ...slide, layoutPath }) : slide;
}

/** What a slide was when an edit of a host got it, for as long as the host copies it with `...`. */
const HANDED = Symbol('handed to the host');
type Handed = PptxSlide & { [HANDED]?: { path: string | undefined; mark: string | undefined } };

/** Marks that are remembered for one document, and how long one may be: a room can write any. */
const MAX_MARKS = 2000;
const MAX_MARK_LENGTH = 1000;

/**
 * The slides of one viewer for its host: what reads hand out, and what an edit of the host makes of
 * them. A slide the host gives back has the mark that the path it holds stood for:
 *
 * - One that comes from the slides the edit was given: the mark of that very slide, also for a copy.
 *   A path the host put there itself is its choice, and stays.
 * - Any other one, held since an earlier read or gone through JSON: the mark that its id had with
 *   this path in the open document, also when the slide was removed or shows another layout since.
 * - A new id the host does not say the source of: the mark all slides with this path share, if none
 *   of them is on the layout of this file by choice. Else it gets the layout the host was shown.
 */
export class HostSlides {
	readonly #marks = new Map<string, string>();
	#load: unknown;

	/** `deckLoad` names the open document (`PptxAiBridge.getDeckLoad`): with it ends what is known. */
	constructor(private readonly deckLoad: () => unknown) {}

	/** `slide` for the host. */
	slide<Slide extends PptxSlide | undefined>(slide: Slide): Slide {
		if (slide) this.#note([slide]);
		return hostSlide(slide);
	}

	/** The slides for the host: the same array when none of them is marked. */
	slides(slides: readonly PptxSlide[]): readonly PptxSlide[] {
		return this.#note(slides) ? keep(slides, slides.map(hostSlide)) : slides;
	}

	/** What `edit`, of the host, makes of `slides`. */
	edit(slides: PptxSlide[], edit: (slides: PptxSlide[]) => PptxSlide[]): PptxSlide[] {
		this.#note(slides);
		if (this.#marks.size === 0) return edit(slides);
		const now = new Map(slides.map((slide) => [slide.id, slide]));
		/** By path: the mark of the slides there, or `undefined` when they do not agree. */
		const shared = new Map<string, string | undefined>();
		for (const slide of slides) {
			const path = pathFor(slide);
			if (path === undefined) continue;
			const mark = standInPath(slide) === undefined ? undefined : slide.layoutPath;
			shared.set(path, shared.has(path) && shared.get(path) !== mark ? undefined : mark);
		}
		const markOf = (slide: Handed): string | undefined => {
			const { id, layoutPath: path, [HANDED]: handed } = slide;
			if (path === undefined) return undefined;
			if (handed) return handed.path === path ? handed.mark : undefined;
			const own = now.get(id);
			if (own && pathFor(own) === path) {
				return own.layoutPath === path ? undefined : own.layoutPath;
			}
			const known = this.#marks.get(keyOf(id, path));
			return known ?? (own ? undefined : shared.get(path));
		};
		const given = slides.map((slide): Handed => {
			const path = pathFor(slide);
			const mark = slide.layoutPath === path ? undefined : slide.layoutPath;
			const next: Handed = { ...slide, [HANDED]: { path, mark } };
			if (path !== undefined) next.layoutPath = path;
			return next;
		});
		return edit(given).map((slide: Handed) => {
			const mark = markOf(slide);
			if (mark === undefined && !(HANDED in slide)) return slide;
			const next: Handed = { ...slide };
			delete next[HANDED];
			if (mark !== undefined) next.layoutPath = mark;
			return next;
		});
	}

	/** Remember the marks of `slides`; whether there are any. */
	#note(slides: readonly PptxSlide[]): boolean {
		const load = this.deckLoad();
		if (load !== this.#load) this.#marks.clear();
		this.#load = load;
		let isMarked = false;
		for (const { id, layoutPath } of slides) {
			const path = standInPath({ layoutPath });
			if (path === undefined) continue;
			isMarked = true;
			const key = keyOf(id, path);
			if (key.length + layoutPath!.length > MAX_MARK_LENGTH) continue;
			// The latest last: the first is the one to forget.
			this.#marks.delete(key);
			this.#marks.set(key, layoutPath!);
		}
		for (const key of this.#marks.keys()) {
			if (this.#marks.size <= MAX_MARKS) break;
			this.#marks.delete(key);
		}
		return isMarked;
	}
}

const keyOf = (id: string, path: string): string => `${path}\n${id}`;
