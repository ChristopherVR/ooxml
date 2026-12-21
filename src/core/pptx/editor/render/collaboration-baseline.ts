/**
 * collaboration-baseline.ts: the slides an editor last shared with its room, which decide what it
 * still has to publish and what it keeps when the room changes. Every binding holds one per session.
 *
 * The baseline is kept as text per slide, so that it outlives the models it was taken from. A slide
 * that came from the room and is still shown counts as unedited without being read again: an edit
 * must put a new slide in its place, as every edit in the viewers does. What is written into such a
 * slide itself is published, but not kept when the room changes first. React does that with the
 * duration and size of a playing video or sound, which it reads again from the media.
 */
import type { PptxSlide, TextSegment } from '../../index';
import type { LiveText } from './collaboration-live-text';
import { liveTextIn, settleLiveText } from './collaboration-live-text';
import { rebaseSlides } from './collaboration-rebase';
import { inlineListBodyText } from './inline-list-body';

export interface RoomBaseline {
	/** Nothing is shared yet: the next publish writes the whole deck. */
	reset: () => void;
	/** `slides` need no publishing. With `fromRoom` false they were never in the room either. */
	take: (slides: readonly PptxSlide[], fromRoom?: boolean) => void;
	matches: (slides: readonly PptxSlide[]) => boolean;
	/**
	 * The room changed to `room`, which becomes the baseline. The result gives the slides to show for
	 * those an editor shows now: the room's with the edits not published yet, or `room` itself when
	 * there are none. It may be called later and more than once.
	 */
	adopt: (room: PptxSlide[]) => (local: readonly PptxSlide[]) => PptxSlide[];
	/**
	 * Run `write` unless `slides` are what is shared already; returns whether it ran. A write that
	 * throws leaves the baseline as it was, so the next publish tries all of it again.
	 */
	publish: (slides: readonly PptxSlide[], write: () => void) => boolean;
}

/** The text of slides handed out from the room, so an untouched one is not written out again. */
const textOfRoomSlide = new WeakMap<PptxSlide, string>();

const freshText = (slide: PptxSlide): string => JSON.stringify(slide) ?? 'null';
const textOf = (slide: PptxSlide): string => textOfRoomSlide.get(slide) ?? freshText(slide);

const sameTexts = (a: readonly string[], b: readonly string[]): boolean =>
	a.length === b.length && a.every((text, index) => text === b[index]);

/** The shared slides as models: those still shown as they were are the local ones themselves. */
function baseSlides(
	shared: readonly string[],
	local: readonly PptxSlide[],
	texts: readonly string[],
): PptxSlide[] {
	let byText: Map<string, PptxSlide> | undefined;
	return shared.map((text, index) => {
		const shown = local[index];
		if (shown && texts[index] === text) {
			return shown;
		}
		byText ??= new Map(local.map((slide, at) => [texts[at] ?? '', slide]));
		return byText.get(text) ?? (JSON.parse(text) as PptxSlide);
	});
}

/** Typing that already reached the room counts as shared (collaboration-live-text.ts). */
function withLiveText(
	base: PptxSlide[],
	local: readonly PptxSlide[],
	live: LiveText | undefined,
): PptxSlide[] {
	if (!live) {
		return base;
	}
	const shown = new Map(local.map((slide) => [slide.id, slide]));
	return base.map((slide) => {
		const own = shown.get(slide.id);
		if (!own || own === slide) {
			return slide;
		}
		const elements = slide.elements.map((element) => {
			const textSegments = live(slide.id, element.id);
			const mine = own.elements.find((item) => item.id === element.id);
			const before = (element as { textSegments?: TextSegment[] }).textSegments;
			const now = (mine as { textSegments?: TextSegment[] } | undefined)?.textSegments;
			// Text being typed is not in the local slides at all until the editor closes.
			if (!textSegments || JSON.stringify(now) === JSON.stringify(before)) {
				return element;
			}
			return { ...element, textSegments, text: inlineListBodyText(textSegments) };
		});
		return { ...slide, elements } as PptxSlide;
	});
}

export function createRoomBaseline(): RoomBaseline {
	let shared: readonly string[] | undefined;
	let fromRoom = false;
	/** The last room change could not be taken in, so the slides shown may be older than the room. */
	let behind = false;
	/** The texts of the last `matches`, which a room change is asked before it is adopted. */
	let matched: { slides: readonly PptxSlide[]; texts: readonly string[] } | undefined;

	const take = (texts: readonly string[] | undefined, known: boolean): void => {
		shared = texts;
		fromRoom = known;
		behind = false;
	};
	const readRoom = (room: readonly PptxSlide[]): readonly string[] => {
		behind = true;
		const texts = matched?.slides === room ? matched.texts : room.map(freshText);
		matched = undefined;
		room.forEach((slide, index) => textOfRoomSlide.set(slide, texts[index]!));
		return texts;
	};
	return {
		reset: () => take(undefined, false),
		take(slides, known = true) {
			take(known ? readRoom(slides) : slides.map(freshText), known);
			settleLiveText(slides);
		},
		matches(slides) {
			const texts = slides.map(freshText);
			matched = { slides, texts };
			return shared !== undefined && sameTexts(texts, shared);
		},
		adopt(room) {
			const before = fromRoom ? shared : undefined;
			const live = liveTextIn(room);
			take(readRoom(room), true);
			settleLiveText(room);
			return (local) => {
				if (!before || local === room) {
					return room;
				}
				try {
					const texts = local.map(textOf);
					return sameTexts(texts, before)
						? room
						: rebaseSlides(
								withLiveText(baseSlides(before, local, texts), local, live),
								local,
								room,
							);
				} catch {
					return room;
				}
			};
		},
		publish(slides, write) {
			const texts = slides.map(freshText);
			if (behind || (shared && sameTexts(texts, shared))) {
				return false;
			}
			const previous = { shared, fromRoom };
			take(texts, true);
			const published = shared;
			try {
				write();
			} catch (error) {
				if (shared === published) {
					take(previous.shared, previous.fromRoom);
				}
				throw error;
			}
			return true;
		},
	};
}
