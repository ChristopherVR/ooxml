/**
 * collaboration-parts-save.ts: complete the slides of a shared deck for a save, with the parts this
 * person's file lacks (`collaboration-parts.ts`).
 */
import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';

import { completeElement, type PartSupply } from '../../core/carried/complete';
import type { ElementCopySource } from '../../core/carried/copy-source';
import { CARRIED_FIELDS } from '../../core/carried/format';
import { unmetParts } from '../../core/carried/shared-parts';
import { readCarried } from '../../core/carried/format';
import { foreignSounds, type SlideSound, soundSourceOf } from '../../core/carried/slide-sounds';
import { parseDataUrlToBytes } from '../../core/utils/data-url-utils';
import { elementName } from '../../core/utils/shape-ids';
import type { SharedParts } from '../../core/utils/shared-model';
import { collaborationMedia } from './collaboration-media';
import { mediaTokenId } from './collaboration-media-token';
import { roomParts, YDOC_PARTS_KEY } from './collaboration-parts';
import {
	BUNDLE,
	MANIFEST,
	ownHas,
	ownSlide,
	ownText,
	readRoomParts,
	rememberFile,
	unpackPart,
} from './collaboration-parts-store';
import type { RoomValues } from './collaboration-room-values';
import type { YDocLike } from './collaboration-sync';

/** How long a save waits for parts and files that are on their way. */
const WAIT_MS = 6000;
const LOOK_MS = 150;

const pause = (ms: number): Promise<void> => new Promise((resolve) => setTimeout(resolve, ms));

function refuse(what: string): never {
	throw new Error(
		`Cannot save the shared presentation: ${what} needs a part of the original file that this person does not have.`,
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
	values: RoomValues,
	slides: readonly PptxSlide[],
	source: ElementCopySource | undefined,
	forEveryone: boolean,
): Promise<SharedParts> {
	const deck = values.parts;
	const docs = values.rooms() as YDocLike[];
	rememberFile(deck, source);
	const readRooms = (): void => {
		for (const ydoc of docs)
			if (roomParts(ydoc).deck === deck) readRoomParts(ydoc, roomParts(ydoc));
	};
	const resolve = (token: string): string | undefined => {
		const id = mediaTokenId(token);
		for (const ydoc of id === undefined ? [] : docs) {
			const file = collaborationMedia(ydoc).resolve(id!);
			if ('url' in file) return file.url;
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
		const live = docs.filter((ydoc) => roomParts(ydoc).session);
		if (live.length === 0) return false;
		const isPending = (token: unknown): boolean => {
			const id = mediaTokenId(token);
			if (id === undefined) return false;
			const files = live.map((ydoc) => collaborationMedia(ydoc).resolve(id));
			return files.some((file) => 'missing' in file && file.missing === 'pending');
		};
		const has = (key: string): boolean =>
			live.some((ydoc) => ydoc.getMap(YDOC_PARTS_KEY).get(key) !== undefined);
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

	const supply: PartSupply = {
		manifest: (part) => deck.manifests.get(part),
		own: (part) => ownSlide(deck, part),
		has: (part) => ownHas(deck, part),
		ownText: (digest) => ownText(deck, digest, false),
		roomText(digest) {
			const bundle = deck.bundles.get(digest);
			return bundle && unpackPart(bundle);
		},
		resolve,
	};
	const completed = new Set<PptxElement>();
	const incomplete: SharedParts['incomplete'][number][] = [];
	for (const { slideId, slide, element } of places) {
		const { id } = element;
		const name = elementName(element);
		const state = await completeElement(element, supply);
		if (state === undefined) continue;
		completed.add(element);
		if (state === 'complete') continue;
		if (forEveryone) refuse(`'${name ?? id}'`);
		incomplete.push({ slideId, elementId: id, place: { slide, name } });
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
	return { completed, incomplete, sounds };
}
