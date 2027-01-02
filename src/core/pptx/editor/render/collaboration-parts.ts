/**
 * collaboration-parts.ts: the parts behind the elements of a shared deck, for whoever lacks the file.
 *
 * The room holds the slides as models. A chart, a diagram or an object names parts of the file it was
 * read from, which only the people who opened that file have. The `pptx:parts` map tells of each
 * slide which parts its ids lead to (`m:<slide part>`, see `core/carried/part-manifest`), who lacks
 * one asks for it (`w:<digest>`), and somebody who has it puts it there (`b:<digest>`: the packed
 * text, or only its size when it is too large for the room). A part nobody asks for is never sent.
 * Layouts, with their master and theme, are shared in the same way (`collaboration-layouts.ts`).
 *
 * This file is what every room needs of it: which slides this page brings, and what is missing. The
 * work is in `collaboration-parts-work.ts`, loaded when a viewer shows a room or a save needs it.
 */
import type { PptxCompatibilityWarning, PptxElement, PptxSlide } from 'ooxml-core/pptx';

import type { ElementCopySource } from '../../core/carried/copy-source';
import { elementName } from '../../core/carried/element-name';
import type { PartManifest } from '../../core/carried/part-manifest';
import type { SourceParts } from '../../core/carried/source-parts';
import { isTemplateElementId } from '../../core/utils/group-ops';
import type { AddLayout } from '../../core/utils/shared-model';
import { REMOTE_PART_MISSING } from '../../core/utils/remote-value-code';
import { forgetLayouts, noRoomLayouts, type RoomLayouts } from './collaboration-layouts';
import { type CollaborationMedia, collaborationMedia, YDOC_PARTS_KEY } from './collaboration-media';
import { mediaTokenId } from './collaboration-media-token';
import { REMOTE_MEDIA_WITHHELD } from './collaboration-remote-values';
import type { YDocLike, YMapLike } from './collaboration-sync';

export const YDOC_SLIDES_KEY = 'pptx:slides';

/** What an open deck knows of parts, for every room it is in; it ends with the deck. */
export interface DeckParts {
	/** Descriptions of slides as rooms have them, by the name of the slide part. */
	readonly manifests: Map<string, PartManifest>;
	/** Parts from rooms, by digest: packed text. */
	readonly bundles: Map<string, Uint8Array>;
	/** The file as it was when it came to a room, and what was imported into it since. */
	readonly files: { readonly source: ElementCopySource; readonly parts: SourceParts }[];
	/** What nobody sent in time, by its key in the room or its digest; a save does not wait for these. */
	readonly given: Set<string>;
	/** The layouts of every room the deck is or was in, by their tag. */
	readonly layouts: Map<string, RoomLayouts>;
}

export const noDeckParts = (): DeckParts => ({
	manifests: new Map(),
	bundles: new Map(),
	files: [],
	given: new Set(),
	layouts: new Map(),
});

/** How a viewer takes part. */
export interface PartsViewer {
	/** The open file; `undefined` while there is none. */
	readonly source: () => ElementCopySource | undefined;
	/** Whether this person may change the room. */
	readonly mayWrite: boolean;
	/** Put a layout from the room into the open file, see `PptxHandler.addSharedLayout`. */
	readonly addLayout?: AddLayout | undefined;
}

interface Session {
	touch: () => void;
	dispose: () => void;
}

/**
 * What this page knows of the parts in one room, with what `collaboration-parts-work.ts` needs of the
 * room. That file gets it here and imports none of it: each import would be one more file to load.
 */
export interface RoomParts {
	readonly ydoc: YDocLike;
	readonly map: () => YMapLike;
	readonly media: CollaborationMedia;
	/** The slides of the room as it has them. */
	readonly slideMaps: () => YMapLike[];
	/** What the room has for a value that may be a token of its media. */
	readonly file: (value: unknown) => ReturnType<CollaborationMedia['resolve']> | undefined;
	/** The elements of a slide that are saved, those of its notes page and of groups included. */
	readonly elementsOf: (slide: PptxSlide) => PptxElement[];
	/** The slide parts that elements of the room are from. */
	readonly known: Set<string>;
	/** Those among them that this page brought, and has not described yet. */
	readonly brought: Set<string>;
	/** The slides as they were last read or written here. */
	slides: readonly PptxSlide[];
	deck: DeckParts;
	readonly layouts: RoomLayouts;
	/** What to say about a slide of the room: which of its objects lack their parts. */
	warningsFor?: (slide: PptxSlide, index: number) => Omit<PptxCompatibilityWarning, 'code'>[];
	session?: Session | undefined;
}

const rooms = new WeakMap<object, RoomParts>();

export function roomParts(ydoc: object): RoomParts {
	let room = rooms.get(ydoc);
	if (!room) {
		const doc = ydoc as YDocLike;
		const media = collaborationMedia(doc);
		room = {
			ydoc: doc,
			map: () => doc.getMap(YDOC_PARTS_KEY),
			media,
			file(value) {
				const id = mediaTokenId(value);
				return id === undefined ? undefined : media.resolve(id);
			},
			slideMaps: () =>
				(doc.getArray(YDOC_SLIDES_KEY).toArray() as YMapLike[]).filter(
					(map) => typeof map?.get === 'function',
				),
			elementsOf,
			known: new Set(),
			brought: new Set(),
			slides: [],
			deck: noDeckParts(),
			layouts: noRoomLayouts(),
		};
		rooms.set(ydoc, room);
	}
	return room;
}

/** What a layout shows is not saved with the slide, nor is an element that lacks an id. */
const saved = (elements: readonly PptxElement[] | undefined): PptxElement[] =>
	(Array.isArray(elements) ? (elements as readonly PptxElement[]) : [])
		.filter(({ id }) => typeof id === 'string' && !isTemplateElementId(id))
		.flatMap((element) =>
			element.type === 'group' ? [element, ...saved(element.children)] : [element],
		);

const elementsOf = ({ elements, notesShapes }: PptxSlide): PptxElement[] => [
	...saved(elements),
	...saved(notesShapes),
];

/**
 * The room has these slides, or is about to get them from this page: then `isNew` tells whether they
 * are of another file than it had.
 */
export function noteSlides(
	ydoc: object,
	slides: readonly PptxSlide[],
	deck: DeckParts,
	isNew?: boolean,
): void {
	const room = roomParts(ydoc);
	if (isNew && room.deck !== deck) {
		room.known.clear();
		room.brought.clear();
		forgetLayouts(room.layouts);
		// At once: the names of the slides stay, and would lead to parts of the file before.
		const map = room.map();
		map.forEach((_value, key) => {
			if (/^[ml]:/u.test(key)) map.delete(key);
		});
	}
	const note = (part: unknown): void => {
		if (typeof part !== 'string' || room.known.has(part)) return;
		room.known.add(part);
		if (isNew !== undefined) room.brought.add(part);
	};
	for (const slide of slides) {
		// Its transition and animations can play sounds.
		note(slide.sourceSlideId ?? slide.id);
		for (const element of elementsOf(slide))
			if (element.carriedParts === undefined) note(element.relationshipSourcePath);
	}
	room.slides = slides;
	room.deck = deck;
	deck.layouts.set(room.layouts.tag, room.layouts);
	room.session?.touch();
}

/** The room `ydoc` is shown by a viewer from now on, until the function this returns is called. */
export function attachRoomParts(ydoc: YDocLike, viewer: PartsViewer): () => void {
	const room = roomParts(ydoc);
	room.layouts.isShown = true;
	let left = false;
	let own: Session | undefined;
	import('./collaboration-parts-work')
		.then(({ startPartsSession }) => {
			if (left) return;
			room.session?.dispose();
			room.session = own = startPartsSession(room, viewer);
		})
		// Without it nothing is asked for or answered: a save says what it is without.
		.catch(() => {});
	return () => {
		left = true;
		own?.dispose();
		if (room.session === own) room.session = undefined;
	};
}

/** Say on a slide read from the room which of its elements lack their parts or files. */
export function warnMissingParts(ydoc: object, slide: PptxSlide, index: number): void {
	for (const warning of slide.warnings ?? []) {
		if (!warning.code.startsWith('COLLABORATION_MEDIA')) continue;
		const element = elementsOf(slide).find(({ id }) => id === warning.elementId);
		warning.place = {
			slide: index + 1,
			name: element && elementName(element),
			...(warning.code === REMOTE_MEDIA_WITHHELD && { tooLarge: true }),
		};
	}
	const found = rooms.get(ydoc)?.warningsFor?.(slide, index);
	if (found?.length)
		slide.warnings = [
			...(slide.warnings ?? []),
			...found.map((warning) => ({ ...warning, code: REMOTE_PART_MISSING })),
		];
}
