/**
 * collaboration-parts-save.ts: complete the slides of a shared deck for a save, with the parts this
 * person's file lacks (`collaboration-parts.ts`).
 */
import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';

import { completeElement, type PartSupply } from '../../core/carried/complete';
import { type ElementCopySource, SHARED_PART_LEFT_OUT } from '../../core/carried/copy-source';
import { elementName } from '../../core/carried/element-name';
import { CARRIED_FIELDS, MAX_CARRIED_LENGTH, readCarried } from '../../core/carried/format';
import { notesObjectsOf } from '../../core/carried/notes-objects';
import { unmetParts } from '../../core/carried/shared-parts';
import {
	foreignSounds,
	placeSlideSounds,
	type SlideSound,
	soundSourceOf,
} from '../../core/carried/slide-sounds';
import { elementRelationshipIds } from '../../core/core/runtime/element-relationship-ids';
import { parseDataUrlToBytes } from '../../core/utils/data-url-utils';
import type { CompatibilityWarningInput } from '../../core/services';
import type { AddLayout, NotesObjects, SharedParts } from '../../core/utils/shared-model';
import { layoutsForSave } from './collaboration-layouts-save';
import type { DeckParts, RoomParts } from './collaboration-parts';
import {
	BUNDLE,
	MANIFEST,
	ownHas,
	ownSlide,
	ownText,
	readRoomParts,
	rememberFile,
	roomText,
} from './collaboration-parts-store';

/**
 * The most characters of parts one save puts together: a few bytes from the room can unpack to a large
 * part, and any number of elements can name it.
 */
const MAX_TEXT = 256 * 1024 * 1024;

/** How long a save waits for parts and files that are on their way. */
const WAIT_MS = 6000;
const LOOK_MS = 150;

const pause = (ms: number): Promise<void> => new Promise((resolve) => setTimeout(resolve, ms));

function refuse(what: string, help = ''): never {
	throw new Error(
		`Cannot save the shared presentation: ${what} needs a part of the original file that this person does not have.${help}`,
	);
}

type Places = readonly {
	readonly slideId: string;
	readonly slide: number;
	readonly element: PptxElement;
}[];

function placesOf(slides: readonly PptxSlide[]): Places {
	const places: { slideId: string; slide: number; element: PptxElement }[] = [];
	const visit = (
		elements: readonly PptxElement[] | undefined,
		slideId: string,
		slide: number,
	): void => {
		for (const element of elements ?? []) {
			places.push({ slideId, slide, element });
			if (element.type === 'group') visit(element.children, slideId, slide);
		}
	};
	for (const [index, { id, elements, notesShapes }] of slides.entries()) {
		visit(elements, id, index + 1);
		visit(notesShapes, id, index + 1);
	}
	return places;
}

export async function completeSharedSlides(
	deck: DeckParts,
	rooms: readonly RoomParts[],
	slides: readonly PptxSlide[],
	source: ElementCopySource | undefined,
	forEveryone: boolean,
	addLayout: AddLayout,
): Promise<SharedParts> {
	rememberFile(deck, source);
	const layouts = layoutsForSave(
		deck,
		rooms.filter((room) => room.deck === deck),
		slides,
		source,
		addLayout,
	);
	const lookAgain = (): void => {
		for (const room of rooms) if (room.deck === deck) room.session?.touch();
	};
	lookAgain();
	const readRooms = (): void => {
		for (const room of rooms) if (room.deck === deck) readRoomParts(room);
	};
	const resolve = (token: string): string | undefined => {
		for (const room of rooms) {
			const file = room.file(token);
			if (file && 'url' in file) return file.url;
		}
		return undefined;
	};
	const places = placesOf(slides);

	const soundsOf = async (slide: PptxSlide) => {
		const source = soundSourceOf(slide);
		return foreignSounds(slide, deck.manifests.get(source), await ownSlide(deck, source));
	};

	/** Whether something is needed that can still come. */
	const isWaiting = async (): Promise<boolean> => {
		await layouts.look();
		const live = rooms.filter(({ session }) => session);
		if (live.length === 0) return false;
		if (layouts.isWaiting()) return true;
		const isPending = (token: unknown): boolean =>
			live.some((room) => {
				const file = room.file(token);
				return !!file && 'missing' in file && file.missing === 'pending';
			});
		const has = (key: string): boolean => live.some(({ map }) => map().get(key) !== undefined);
		const canCome = async (digest: string | undefined, from: string): Promise<boolean> => {
			// Whoever brought the slide describes it a moment later, unless their release cannot.
			if (digest === undefined) return !deck.given.has(MANIFEST + from);
			const isHere = deck.bundles.has(digest) || has(BUNDLE + digest) || deck.given.has(digest);
			return !isHere && !(await ownText(deck, digest, false));
		};
		for (const { element } of places) {
			const fields = element as unknown as Record<string, unknown>;
			if (CARRIED_FIELDS.some((field) => isPending(fields[field]))) return true;
			const from = element.relationshipSourcePath;
			if (!from) continue;
			const unmet = unmetParts(
				element,
				deck.manifests.get(from),
				await ownSlide(deck, from),
				(part) => ownHas(deck, part),
			);
			for (const { digest } of unmet) if (await canCome(digest, from)) return true;
		}
		for (const slide of slides)
			for (const { digest } of (await soundsOf(slide)).values())
				if (await canCome(digest, soundSourceOf(slide))) return true;
		return false;
	};

	readRooms();
	for (const end = Date.now() + WAIT_MS; Date.now() < end && (await isWaiting()); readRooms())
		await pause(LOOK_MS);

	let left = MAX_TEXT;
	const take = (text: string | null | undefined): string | undefined => {
		if (!text || text.length > left) return undefined;
		left -= text.length;
		return text;
	};
	const supply: PartSupply = {
		manifest: (part) => deck.manifests.get(part),
		own: (part) => ownSlide(deck, part),
		has: (part) => ownHas(deck, part),
		ownText: async (digest) => take(await ownText(deck, digest, false)),
		roomText(digest) {
			const bundle = deck.bundles.get(digest);
			if (!bundle || left <= 0) return undefined;
			const text = roomText(digest, bundle);
			if (text) return take(text);
			// It had to be unpacked as well. Somebody else can still have the right one.
			left -= MAX_CARRIED_LENGTH;
			lookAgain();
			return undefined;
		},
		resolve,
	};
	const warnings: CompatibilityWarningInput[] = [];
	const warn = (
		slideId: string,
		elementId: string,
		place: NonNullable<CompatibilityWarningInput['place']>,
	): void => {
		warnings.push({
			code: SHARED_PART_LEFT_OUT,
			message: `Element '${elementId}' came from the shared presentation, and a part of it could not be saved.`,
			scope: 'save',
			slideId,
			elementId,
			place,
		});
	};
	/** Whether a file or part of it is in none of the rooms because it is too large for them. */
	const isTooLarge = (element: PptxElement, slide: number): boolean => {
		const parts = deck.manifests.get(element.relationshipSourcePath ?? '')?.parts;
		const sizes = [...(parts ? elementRelationshipIds(element) : [])].flatMap((id) =>
			rooms.map((room) => room.map().get(BUNDLE + parts?.get(id)?.digest)),
		);
		const told = slides[slide - 1]?.warnings ?? [];
		return (
			told.some(({ elementId, place }) => elementId === element.id && place?.tooLarge) ||
			sizes.some((size) => typeof size === 'number' && size > 0)
		);
	};
	/** The elements that got parts, until something of them is told to be missing. */
	const completed = new Map<PptxElement, (() => void) | undefined>();
	for (const { slideId, slide, element } of places) {
		const { id } = element;
		const name = elementName(element);
		// What was inserted during the session is in no file yet: that a picture is too large to share
		// must not keep everybody's other work out of the file.
		const isOfFile = element.relationshipSourcePath !== undefined;
		const state = await completeElement(element, supply);
		if (state === undefined) continue;
		const tell = (): void => {
			completed.set(element, undefined);
			warn(slideId, id, { slide, name, ...(isTooLarge(element, slide) && { tooLarge: true }) });
		};
		completed.set(element, tell);
		if (state === 'complete') continue;
		if (forEveryone && isOfFile && state !== 'own') refuse(`'${name ?? id}'`);
		tell();
	}
	const sounds = new Map<PptxSlide, Map<string, SlideSound | undefined>>();
	for (const [index, slide] of slides.entries()) {
		const found = new Map<string, SlideSound | undefined>();
		for (const [id, { digest, name }] of await soundsOf(slide)) {
			const text =
				digest && ((await supply.ownText(digest)) ?? supply.roomText(digest) ?? undefined);
			const [part] = readCarried(text || undefined)?.parts.values() ?? [];
			const bytes = parseDataUrlToBytes(`data:;base64,${part?.data ?? ''}`)?.bytes;
			if (!bytes?.length && forEveryone) refuse(`a sound of slide ${index + 1}`);
			found.set(id, bytes?.length && name ? { name, bytes } : undefined);
		}
		if (found.size > 0) sounds.set(slide, found);
	}
	// The slides can be from a layout that came with the last look.
	await layouts.look();
	await layouts.finish(({ slide, index, tooLarge, isElsewhere }) => {
		// The file would have another layout for everybody.
		if (forEveryone && isElsewhere)
			refuse(`the layout of slide ${index + 1}`, ' To save it, give the slide another layout.');
		warn(slide.id, slide.id, {
			slide: index + 1,
			isLayout: true,
			...(tooLarge && { tooLarge: true }),
		});
	});
	const notes = new Map<PptxSlide, NotesObjects>();
	for (const [index, slide] of slides.entries()) {
		const objects = notesObjectsOf(slide, index + 1);
		if (objects) notes.set(slide, objects);
	}
	return {
		warnings,
		notes,
		// A layout that was edited here is another one from now on.
		saved: lookAgain,
		leftOut(element) {
			completed.get(element)?.();
			return completed.has(element);
		},
		async placeSounds(zip, saved) {
			for (const [index, slide] of saved.entries()) {
				const found = sounds.get(slide);
				if (found && (await placeSlideSounds(zip, slide, found)))
					warn(slide.id, slide.id, { slide: index + 1, isSound: true });
			}
		},
	};
}
