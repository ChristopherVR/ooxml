/**
 * collaboration-parts-session.ts: keeps the parts of a room complete while a viewer shows it.
 *
 * One pass, some time after a change: describe the slides this page brought, ask for what this
 * person's file lacks, answer what others ask for, and note what nobody has sent
 * (`collaboration-parts.ts` has the format). Nothing here is part of the deck or of its history, so
 * all of it is written with an origin of its own.
 */
import { writeManifest } from '../../core/carried/part-manifest';
import { unmetParts } from '../../core/carried/shared-parts';
import { foreignSounds, slideSoundIds, soundSourceOf } from '../../core/carried/slide-sounds';
import type { PptxElement } from '../../core/types';
import { createLayoutsPass } from './collaboration-layouts-session';
import type { PartsViewer, RoomParts } from './collaboration-parts';
import {
	BUNDLE,
	MANIFEST,
	ownHas,
	ownSlide,
	ownText,
	packPart,
	readRoomParts,
	rememberFile,
	roomText,
	WANTED,
} from './collaboration-parts-store';
import {
	type MissingPart,
	type MissingParts,
	missingWarnings,
} from './collaboration-parts-warnings';
import type { YMapLike, YTransactionLike } from './collaboration-sync';

export const PARTS_ORIGIN = 'pptx-viewer:parts';

/** After a change: people type, and slides arrive one after the other. */
const PAUSE_MS = 300;
/** Who described the slide answers at once; anybody else only when they do not. */
const STAND_IN_MS = 1500;
/** How often to look whether this person's own file is open by now, each time after twice as long. */
const LOOKS = 9;
/** After this long without an answer a part counts as missing. */
export const GIVE_UP_MS = 15_000;
/** How often this page answers for one part: it is asked again after space was made for others. */
const MAX_ANSWERS = 5;
/** A description is small; one of this size goes in even when files have filled the room. */
const SMALL = 16 * 1024;

interface PartsMap extends YMapLike {
	observe?: (handler: (event: unknown, transaction: YTransactionLike) => void) => void;
	unobserve?: (handler: (event: unknown, transaction: YTransactionLike) => void) => void;
}

interface Need {
	readonly digest: string | undefined;
	readonly slideId: string;
	readonly elementId: string;
	readonly source: string;
	readonly isMedia?: boolean | undefined;
}

const sameMissing = (a: MissingParts, b: MissingParts): boolean =>
	JSON.stringify([...a].map(([id, of]) => [id, [...of]])) ===
	JSON.stringify([...b].map(([id, of]) => [id, [...of]]));

export function startPartsSession(
	room: RoomParts,
	viewer: PartsViewer,
): { touch: () => void; dispose: () => void } {
	const { ydoc, media } = room;
	const map = (): PartsMap => room.map();
	/** Slide parts this page described. */
	const described = new Set<string>();
	/** When this page first lacked something. */
	const since = new Map<string, number>();
	/** When this page first saw somebody ask for something. */
	const asked = new Map<string, number>();
	const answers = new Map<string, number>();
	/** Parts that were too large, asked for again once the room had space. */
	const retried = new Set<string>();
	let told: MissingParts = new Map();
	let needs: { key: string; list: Need[] } | undefined;
	let timer: ReturnType<typeof setTimeout> | undefined;
	let due = Infinity;
	let running = false;
	let disposed = false;
	let looks = 0;

	const schedule = (delay: number): void => {
		const at = Date.now() + delay;
		if (disposed || at >= due) return;
		clearTimeout(timer);
		due = at;
		timer = setTimeout(() => {
			due = Infinity;
			void pass();
		}, delay);
	};

	const write = (change: () => void): void => ydoc.transact(change, PARTS_ORIGIN);
	const passLayouts = createLayoutsPass(room, viewer, {
		write,
		schedule,
		isDisposed: () => disposed,
	});

	async function describeOwn(): Promise<void> {
		for (const part of [...room.brought]) {
			rememberFile(room.deck, viewer.source(), part);
			const manifest = room.deck.manifests.get(part) ?? (await ownSlide(room.deck, part))?.manifest;
			if (disposed || !room.brought.has(part)) return;
			// The file is still being opened.
			if (!manifest && room.deck.files.length === 0) return;
			room.brought.delete(part);
			if (!manifest || manifest.parts.size + manifest.links.size + manifest.slides.size === 0)
				continue;
			const file = room.slides.find(({ id }) => id === part)?.packageFingerprint;
			const text = writeManifest({ ...manifest, file });
			if (text.length > SMALL && text.length > (media.space()?.left ?? Infinity)) continue;
			described.add(part);
			if (map().get(MANIFEST + part) !== text) write(() => map().set(MANIFEST + part, text));
		}
	}

	async function findNeeds(): Promise<Need[]> {
		const key = JSON.stringify([
			room.deck.manifests.size,
			room.deck.files.length,
			room.slides.map(({ elements, notesShapes, ...slide }) => [
				slide.id,
				[...slideSoundIds({ ...slide, elements })],
				[...elements, ...(notesShapes ?? [])].map(({ id: own, relationshipSourcePath: from }) => [
					own,
					from,
				]),
			]),
		]);
		if (needs?.key === key) return needs.list;
		const list: Need[] = [];
		const add = async (element: PptxElement, slideId: string): Promise<void> => {
			const source = element.relationshipSourcePath;
			if (!source) return;
			const manifest = room.deck.manifests.get(source);
			const own = await ownSlide(room.deck, source);
			const unmet = unmetParts(element, manifest, own, (part) => ownHas(room.deck, part));
			for (const { digest, hasOwn, isMedia } of unmet)
				if (!hasOwn || digest)
					list.push({ digest, slideId, elementId: hasOwn ? '' : element.id, source, isMedia });
		};
		for (const slide of room.slides) {
			for (const element of room.elementsOf(slide)) await add(element, slide.id);
			const source = soundSourceOf(slide);
			const own = await ownSlide(room.deck, source);
			// The slide stands for its sounds, which have no name.
			for (const { digest } of foreignSounds(slide, room.deck.manifests.get(source), own).values())
				list.push({ digest, slideId: slide.id, elementId: slide.id, source });
		}
		needs = { key, list };
		return list;
	}

	/** Ask for what is needed, and tell what stays missing. */
	async function askFor(list: readonly Need[]): Promise<void> {
		const missing = new Map<string, Map<string, MissingPart>>();
		const wanted = new Set<string>();
		let isOpen = false;
		for (const { digest, slideId, elementId, source, isMedia } of list) {
			let reason: MissingPart | undefined;
			if (digest && room.deck.bundles.has(digest)) continue;
			if (digest && (await ownText(room.deck, digest, false))) continue;
			const key = digest ?? MANIFEST + source;
			const start = since.get(key) ?? Date.now();
			since.set(key, start);
			const wait = start + GIVE_UP_MS - Date.now();
			const size = digest && map().get(BUNDLE + digest);
			if (typeof size === 'number') {
				reason = 'withheld';
				if (size > 0 && size <= (media.space()?.left ?? 0) && !retried.has(digest!)) {
					retried.add(digest!);
					wanted.add(digest!);
				}
			} else if (wait <= 0) reason = 'missing';
			else {
				isOpen ||= viewer.mayWrite && elementId !== '';
				schedule(wait + 1);
			}
			if (reason) room.deck.given.add(key);
			// Such a room keeps media with the host alone.
			const mayAsk = !(isMedia && media.requiresHostStorage());
			if (reason !== 'withheld' && mayAsk && digest && map().get(WANTED + digest) === undefined)
				wanted.add(digest);
			// An empty id: this file has another version of it, which a save keeps.
			if (!reason || elementId === '' || !viewer.mayWrite) continue;
			const slide = missing.get(slideId) ?? new Map<string, MissingPart>();
			slide.set(elementId, slide.get(elementId) ?? reason);
			missing.set(slideId, slide);
		}
		if (disposed) return;
		if (viewer.mayWrite && wanted.size > 0)
			write(() => wanted.forEach((digest) => map().set(WANTED + digest, 1)));
		// One notice, once every answer is here or overdue.
		if (!isOpen && !sameMissing(missing, told)) {
			told = missing;
			room.warningsFor = missingWarnings(missing, room.elementsOf);
			media.readAgain();
		}
	}

	/** Remove parts of slides nobody has any more, which somebody could still ask for again. */
	function makeSpace(): void {
		const used = new Set<string>();
		for (const { digest } of [...room.deck.manifests]
			.filter(([part]) => room.known.has(part))
			.flatMap(([, manifest]) => [...manifest.parts.values()]))
			used.add(digest);
		const unused: string[] = [];
		map().forEach((_value, key) => {
			if (key.startsWith(BUNDLE) && !used.has(key.slice(2))) unused.push(key);
		});
		if (unused.length > 0) write(() => unused.forEach((key) => map().delete(key)));
	}

	async function answer(): Promise<void> {
		const open: string[] = [];
		map().forEach((_value, key) => {
			if (key.startsWith(WANTED)) open.push(key.slice(2));
		});
		if (open.length === 0) return;
		const mine = new Set(
			[...described].flatMap((part) =>
				[...(room.deck.manifests.get(part)?.parts.values() ?? [])].map(({ digest }) => digest),
			),
		);
		for (const digest of open) {
			const times = answers.get(digest) ?? 0;
			if (times >= MAX_ANSWERS) continue;
			const first = asked.get(digest) ?? Date.now();
			asked.set(digest, first);
			const wait = mine.has(digest) ? 0 : first + STAND_IN_MS * (1 + Math.random()) - Date.now();
			if (wait > 0) {
				schedule(wait);
				continue;
			}
			const text = await ownText(room.deck, digest, true);
			const packed = text === undefined ? room.deck.bundles.get(digest) : undefined;
			if (disposed) return;
			if (text === undefined && !(packed && roomText(digest, packed))) continue;
			// Asked for although it is there: then it can be something else.
			const isThere = (): boolean => {
				const entry = map().get(BUNDLE + digest);
				return entry instanceof Uint8Array && roomText(digest, entry) !== undefined;
			};
			answers.set(digest, times + 1);
			if (isThere()) {
				write(() => map().delete(WANTED + digest));
				continue;
			}
			const bytes = packed ?? (text ? packPart(text) : undefined);
			const isFull = (): boolean =>
				bytes !== undefined && bytes.length > (media.space()?.left ?? Infinity);
			if (isFull()) makeSpace();
			write(() => {
				map().delete(BUNDLE + digest);
				map().set(BUNDLE + digest, bytes && !isFull() ? bytes : (bytes?.length ?? 0));
				map().delete(WANTED + digest);
			});
		}
	}

	async function pass(): Promise<void> {
		if (disposed) return;
		if (running) {
			schedule(PAUSE_MS);
			return;
		}
		running = true;
		try {
			if (room.deck.files.length === 0) rememberFile(room.deck, viewer.source());
			if (viewer.mayWrite) await describeOwn();
			readRoomParts(room);
			if (room.deck.files.length > 0) await askFor(await findNeeds());
			// The room can be here first. A save looks once more (`touch`).
			else if (looks < LOOKS) schedule(PAUSE_MS * 2 ** looks++);
			if (viewer.mayWrite && !disposed) await answer();
			if (!disposed) await passLayouts();
		} catch {
			// A part of the file cannot be read: a save says what it leaves out.
		} finally {
			running = false;
		}
	}

	const onChange = (_event: unknown, transaction: YTransactionLike): void => {
		if (transaction.origin !== PARTS_ORIGIN) schedule(0);
	};
	map().observe?.(onChange);
	schedule(0);
	return {
		touch: () => schedule(PAUSE_MS),
		dispose() {
			disposed = true;
			clearTimeout(timer);
			map().unobserve?.(onChange);
		},
	};
}
