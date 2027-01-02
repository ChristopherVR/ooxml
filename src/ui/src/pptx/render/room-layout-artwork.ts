/**
 * The layout pictures and shapes of slides that change in a shared session. The room carries a
 * slide's own shapes and the path of its layout, so when somebody adds a slide or gives one another
 * layout, every other page reads that layout's artwork from its own copy of the presentation.
 *
 * @module render/room-layout-artwork
 */
import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';

import { shownLayoutPath } from 'ooxml-core/pptx/editor/render/collaboration-layout-names';

import { isPendingSlide } from './controller/progressive-deck-controller';
import { isTemplateElement } from './element';
import type { TemplateElementMap } from './template-editing';

/** The two methods of the presentation handler this reads artwork with. */
export interface RoomLayoutSource {
	slideLayoutPath(slideId: string): string | undefined;
	followSlideLayout(slideId: string, layoutPath: string): Promise<PptxElement[]>;
}

export interface RoomLayoutArtworkPort {
	/** The handler of the open presentation, or nothing before it is loaded. */
	getHandler: () => RoomLayoutSource | null | undefined;
	/** The deck itself, not a gallery preview that shows over it. */
	getSlides: () => readonly PptxSlide[];
	getTemplateElements: () => TemplateElementMap;
	/** Change the inherited shapes the editor keeps per slide. No undo step. */
	updateTemplateElements: (update: (map: TemplateElementMap) => TemplateElementMap) => void;
}

export interface RoomLayoutArtwork {
	/** The room is about to replace `previous`, the slides the kept artwork belongs to. */
	roomChanging(previous: readonly PptxSlide[]): void;
	/** The room's slides are in place: read the artwork of those whose layout is new here. */
	roomChanged(): void;
}

/**
 * The layout a slide shows. One that the room has and this presentation lacks keeps its name from the
 * room, which gives no artwork.
 */
const layoutOf = ({ layoutPath }: PptxSlide): string | undefined =>
	shownLayoutPath(layoutPath) ?? layoutPath;

export function createRoomLayoutArtwork(port: RoomLayoutArtworkPort): RoomLayoutArtwork {
	/** The layout each slide had when its artwork was last right. */
	let before: Map<string, string | undefined> | undefined;
	/** The layouts being read, by slide. */
	const reading = new Map<string, string>();
	let queue: Promise<void> = Promise.resolve();

	function needsArtwork(
		slide: PptxSlide,
		known: ReadonlyMap<string, string | undefined>,
		handler: RoomLayoutSource,
		kept: TemplateElementMap,
	): boolean {
		const { id } = slide;
		const layoutPath = layoutOf(slide);
		// A slide that brings its inherited shapes along has them already.
		if (!layoutPath || isPendingSlide(slide) || slide.elements.some(isTemplateElement)) {
			return false;
		}
		if (reading.get(id) === layoutPath) {
			return false;
		}
		// A slide shown here with this layout has its artwork, or gets it from the edit that made it.
		if (known.has(id)) {
			return known.get(id) !== layoutPath;
		}
		return !Object.hasOwn(kept, id) || handler.slideLayoutPath(id) !== layoutPath;
	}

	/** One after the other: reading a layout uses state the handler has once. */
	async function read(handler: RoomLayoutSource, wanted: Map<string, string>): Promise<void> {
		const found: [string, PptxElement[]][] = [];
		for (const [id, layoutPath] of wanted) {
			if (reading.get(id) !== layoutPath || port.getHandler() !== handler) {
				continue;
			}
			const artwork = await handler.followSlideLayout(id, layoutPath).catch(() => undefined);
			if (artwork) {
				found.push([id, artwork]);
			}
		}
		const layouts = new Map(port.getSlides().map((slide) => [slide.id, layoutOf(slide)]));
		const current = found.filter(
			([id]) =>
				port.getHandler() === handler &&
				reading.get(id) === wanted.get(id) &&
				layouts.get(id) === wanted.get(id),
		);
		for (const [id, layoutPath] of wanted) {
			if (reading.get(id) === layoutPath) {
				reading.delete(id);
			}
		}
		if (current.length > 0) {
			port.updateTemplateElements((map) => ({ ...map, ...Object.fromEntries(current) }));
		}
	}

	return {
		roomChanging(previous) {
			before ??= new Map();
			for (const slide of previous) {
				if (!before.has(slide.id)) {
					before.set(slide.id, layoutOf(slide));
				}
			}
		},
		roomChanged() {
			const known = before;
			before = undefined;
			const handler = port.getHandler();
			// Without a presentation there is nothing to read: the room's slides come again after it loads.
			if (!known || !handler) {
				return;
			}
			const kept = port.getTemplateElements();
			const wanted = new Map<string, string>();
			for (const slide of port.getSlides()) {
				const layoutPath = layoutOf(slide);
				if (layoutPath && needsArtwork(slide, known, handler, kept)) {
					wanted.set(slide.id, layoutPath);
					reading.set(slide.id, layoutPath);
				} else if (reading.get(slide.id) !== layoutPath) {
					reading.delete(slide.id);
				}
			}
			if (wanted.size > 0) {
				queue = queue.then(() => read(handler, wanted));
			}
		},
	};
}
