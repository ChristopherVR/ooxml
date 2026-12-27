/**
 * collaboration-parts.ts: the parts behind the elements of a shared deck, for whoever lacks the file.
 *
 * The room holds the slides as models. A chart, a diagram or an object names parts of the file it was
 * read from, which only the people who opened that file have. The `pptx:parts` map tells of each
 * slide which parts its ids lead to (`m:<slide part>`, see `core/carried/part-manifest`), who lacks
 * one asks for it (`w:<digest>`), and somebody who has it puts it there (`b:<digest>`: the packed
 * text, or only its size when it is too large for the room). A part nobody asks for is never sent.
 *
 * This file is what every room needs of it: which slides this page brings, and what is missing. The
 * work is in `collaboration-parts-session.ts`, loaded when a viewer shows a room.
 */
import type { PptxCompatibilityWarning, PptxElement, PptxSlide } from 'ooxml-core/pptx';

import type { ElementCopySource } from '../../core/carried/copy-source';
import type { PartManifest } from '../../core/carried/part-manifest';
import type { SourceParts } from '../../core/carried/source-parts';
import { isTemplateElementId } from '../../core/utils/group-ops';
import { elementName } from '../../core/utils/shape-ids';
import type { YDocLike } from './collaboration-sync';

export const YDOC_PARTS_KEY = 'pptx:parts';

/**
 * Warning code for an object whose original data nobody in the session has sent, or is too large to
 * send.
 */
export const REMOTE_PART_MISSING = 'COLLABORATION_PART_MISSING';

export type MissingPart = 'missing' | 'withheld';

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
}

export const noDeckParts = (): DeckParts => ({
	manifests: new Map(),
	bundles: new Map(),
	files: [],
	given: new Set(),
});

/** How a viewer takes part. */
export interface PartsViewer {
	/** The open file; `undefined` while there is none. */
	readonly source: () => ElementCopySource | undefined;
	/** Whether this person may change the room. */
	readonly mayWrite: boolean;
}

interface Session {
	touch: () => void;
	dispose: () => void;
}

/** What this page knows of the parts in one room. */
export interface RoomParts {
	/** The slide parts that elements of the room are from. */
	readonly known: Set<string>;
	/** Those among them that this page brought, and has not described yet. */
	readonly brought: Set<string>;
	/** The slides as they were last read or written here. */
	slides: readonly PptxSlide[];
	deck: DeckParts;
	/** By slide and element. */
	missing: ReadonlyMap<string, ReadonlyMap<string, MissingPart>>;
	session?: Session | undefined;
}

const rooms = new WeakMap<object, RoomParts>();

export function roomParts(ydoc: object): RoomParts {
	let room = rooms.get(ydoc);
	if (!room) {
		room = {
			known: new Set(),
			brought: new Set(),
			slides: [],
			deck: noDeckParts(),
			missing: new Map(),
		};
		rooms.set(ydoc, room);
	}
	return room;
}

/** Every element of a slide that is saved, groups included: what a layout shows is not. */
export function eachElement(
	elements: readonly PptxElement[] | undefined,
	visit: (element: PptxElement) => void,
): void {
	for (const element of Array.isArray(elements) ? (elements as readonly PptxElement[]) : []) {
		if (isTemplateElementId(element.id)) continue;
		visit(element);
		if (element.type === 'group') eachElement(element.children, visit);
	}
}

function eachSource(slides: readonly PptxSlide[], visit: (part: string) => void): void {
	const note = ({ relationshipSourcePath: source, carriedParts }: PptxElement): void => {
		if (typeof source === 'string' && carriedParts === undefined) visit(source);
	};
	for (const slide of slides) {
		// Its transition and animations can play sounds.
		visit(slide.sourceSlideId ?? slide.id);
		eachElement(slide.elements, note);
		eachElement(slide.notesShapes, note);
	}
}

/** The room has these slides. */
export function noteSlidesRead(ydoc: object, slides: readonly PptxSlide[], deck: DeckParts): void {
	const room = roomParts(ydoc);
	eachSource(slides, (part) => room.known.add(part));
	room.slides = slides;
	room.deck = deck;
	room.session?.touch();
}

/** The room is about to get these slides; `isNew` when they are of another file than it had. */
export function noteSlidesWritten(
	ydoc: YDocLike,
	slides: readonly PptxSlide[],
	deck: DeckParts,
	isNew: boolean,
): void {
	const room = roomParts(ydoc);
	if (isNew && room.deck !== deck) {
		room.known.clear();
		room.brought.clear();
		// At once: the names of the slides stay, and would lead to parts of the file before.
		const map = ydoc.getMap(YDOC_PARTS_KEY);
		const old: string[] = [];
		map.forEach((_value, key) => {
			if (key.startsWith('m:')) old.push(key);
		});
		for (const key of old) map.delete(key);
	}
	eachSource(slides, (part) => {
		if (room.known.has(part)) return;
		room.known.add(part);
		room.brought.add(part);
	});
	room.slides = slides;
	room.deck = deck;
	room.session?.touch();
}

/** The room `ydoc` is shown by a viewer from now on, until the function this returns is called. */
export function attachRoomParts(ydoc: YDocLike, viewer: PartsViewer): () => void {
	const room = roomParts(ydoc);
	let left = false;
	let own: Session | undefined;
	import('./collaboration-parts-session').then(
		({ startPartsSession }) => {
			if (left) return;
			room.session?.dispose();
			room.session = own = startPartsSession(ydoc, room, viewer);
		},
		// Without it nothing is asked for or answered: a save says what it is without.
		() => {},
	);
	return () => {
		left = true;
		own?.dispose();
		if (room.session === own) room.session = undefined;
	};
}

/** Characters and bytes the parts take of what the room holds. */
export function partsSize(ydoc: YDocLike): number {
	let size = 0;
	ydoc.getMap(YDOC_PARTS_KEY).forEach((value) => {
		size += (value as { length?: number } | undefined)?.length ?? 0;
	});
	return size;
}

/** Say on a slide read from the room which of its elements lack their parts. */
export function warnMissingParts(ydoc: object, slide: PptxSlide, index: number): void {
	const missing = rooms.get(ydoc)?.missing.get(slide.id);
	if (!missing) return;
	const names = new Map<string, string | undefined>();
	eachElement([...slide.elements, ...(slide.notesShapes ?? [])], (element) => {
		names.set(element.id, elementName(element));
	});
	const warnings = [...missing].flatMap(([elementId, reason]): PptxCompatibilityWarning[] => {
		// A sound is told of under the slide itself.
		if (!names.has(elementId) && elementId !== slide.id) return [];
		return [
			{
				code: REMOTE_PART_MISSING,
				message: `The original data of the object is ${reason}.`,
				severity: 'warning',
				scope: 'element',
				slideId: slide.id,
				elementId,
				place: {
					slide: index + 1,
					...(names.has(elementId) ? { name: names.get(elementId) } : { isSound: true }),
					...(reason === 'withheld' && { tooLarge: true }),
				},
			},
		];
	});
	if (warnings.length > 0) slide.warnings = [...(slide.warnings ?? []), ...warnings];
}
