/**
 * The working half of `slide-changes-controller.ts`, loaded once the page is in a room: it compares
 * what each slide of the room holds with what this person has seen of it.
 *
 * What was seen is kept as short codes in the same store as read comments: one for the room, one
 * for each slide, and one for each thing a slide held. A room or a deck seen for the first time has
 * nothing to compare with, so none of it is marked. A change made at this page to a slide that had
 * nothing unseen is seen.
 *
 * @module render/controller/slide-changes-session
 */
import { sha256 } from 'ooxml-core/digest';
import {
	fingerprintRoomSlides,
	noteSlideAuthor,
	roomsOfDeck,
	type RoomSlideFingerprint,
	SLIDE_CHANGE_PARTS,
	slideAuthor,
	slideIdsOfEvents,
	YDOC_CHANGES_KEY,
} from 'ooxml-core/pptx/editor/render/collaboration-slide-changes';
import {
	type YDeepObserver,
	type YDocLike,
	YDOC_SLIDES_KEY,
} from 'ooxml-core/pptx/editor/render/collaboration-sync';

import { COMMENT_READ_DATABASE } from '../../../comments/read-state-database';
import {
	createCommentReadStore,
	createMemoryCommentReadStore,
} from '../../../comments/read-state-store';
import { type SharedSlideRoom, sharedSlideRooms } from '../shared-slide-rooms';
import type { SlideChange, SlideChangesDeps, SlideChangesState } from './slide-changes-controller';

export interface SlideChangesSession {
	sync(): void;
	markAllRead(): boolean;
	dispose(): void;
}

/** How long a slide is shown before its changes count as seen. */
export const SLIDE_SEEN_DWELL_MS = 1000;
/** Changes are compared at most this often. */
const COMPARE_MS = 250;
const RETRY_MS = 30_000;
const AUTHOR_ORIGIN = 'pptx-slide-author';

const code = (...parts: readonly string[]): string =>
	Array.from(sha256(new TextEncoder().encode(parts.join('\0'))).subarray(0, 16), (byte) =>
		byte.toString(16).padStart(2, '0'),
	).join('');

interface Observable {
	observe?(handler: () => void): void;
	unobserve?(handler: () => void): void;
}

export function createSlideChangesSession(
	deps: SlideChangesDeps,
	publish: (state: SlideChangesState | undefined) => void,
): SlideChangesSession {
	const { provider } = deps.settings().state;
	const kept = provider ?? createCommentReadStore(COMMENT_READ_DATABASE);
	const memory = createMemoryCommentReadStore();
	const store = () => (deps.settings().remember ? kept : memory);
	let room: SharedSlideRoom | undefined;
	let detach: (() => void) | undefined;
	let disposed = false;
	/** Codes of what was seen, and those already asked for. */
	let known = new Set<string>();
	let asked = new Set<string>();
	let established = false;
	let slides: RoomSlideFingerprint[] = [];
	let previous = new Map<string, string>();
	/** Slides that changes from the room touched since the last comparison. */
	let touched = new Set<string>();
	let unread = new Map<string, Omit<SlideChange, 'index'>>();
	let timer: ReturnType<typeof setTimeout> | undefined;
	let comparing = false;
	let again = false;
	let dwell: { id: string; timer: ReturnType<typeof setTimeout> } | undefined;
	let published = '';

	/** Open rooms the deck is not tied to yet: a sharer's is tied when it writes the deck there. */
	const waiting = new Map<object, () => void>();
	let self: SlideChangesSession | undefined;
	const stopWaiting = (): void => {
		for (const stop of waiting.values()) stop();
		waiting.clear();
	};
	const waitFor = (open: readonly SharedSlideRoom[]): void => {
		for (const { doc } of open) {
			if (waiting.has(doc)) continue;
			const array = (doc as YDocLike).getArray(YDOC_SLIDES_KEY);
			// After the write that ties the deck, not within it.
			const written: YDeepObserver = () => queueMicrotask(() => !disposed && self?.sync());
			array.observeDeep(written);
			waiting.set(doc, () => array.unobserveDeep(written));
		}
	};

	const slideCode = (id: string) => code('ooxml-slide', room!.roomKey, id);
	const codesOf = ({ id, parts }: RoomSlideFingerprint) => [
		slideCode(id),
		...SLIDE_CHANGE_PARTS.map((part) =>
			code('ooxml-slide-part', room!.roomKey, id, part, parts[part]),
		),
	];
	const combined = ({ parts }: RoomSlideFingerprint) =>
		SLIDE_CHANGE_PARTS.map((part) => parts[part]).join();

	const remember = (codes: readonly string[]): void => {
		for (const each of codes) {
			known.add(each);
			asked.add(each);
		}
		// A failure costs only the memory of it.
		if (codes.length > 0) {
			store()
				.markRead(codes)
				.catch(() => {});
		}
	};

	const changeOf = (slide: RoomSlideFingerprint): Omit<SlideChange, 'index'> | undefined => {
		const codes = codesOf(slide);
		const isNew = !known.has(codes[0]!);
		const parts = isNew ? [] : SLIDE_CHANGE_PARTS.filter((_, i) => !known.has(codes[i + 1]!));
		if (!isNew && parts.length === 0) return undefined;
		return { id: slide.id, isNew, parts, author: slideAuthor(room!.doc as YDocLike, slide) };
	};

	const findUnread = (): void => {
		unread = new Map(
			slides.flatMap((slide) => {
				const change = changeOf(slide);
				return change ? [[slide.id, change] as const] : [];
			}),
		);
	};

	const publishState = (): void => {
		if (!room || !established) return;
		const shown = deps.slides();
		const entries = shown.flatMap((slide, index) => {
			const change = unread.get(slide.id);
			return change ? [{ ...change, index }] : [];
		});
		const signature = `${shown.length}|${JSON.stringify(entries)}`;
		if (signature === published) return;
		published = signature;
		publish({ count: entries.length, changed: shown.map(({ id }) => unread.has(id)), entries });
	};

	const stopDwell = (): void => {
		if (dwell) clearTimeout(dwell.timer);
		dwell = undefined;
	};

	/** Counts the slide on screen as seen once it was shown for a second. */
	const watchCurrent = (): void => {
		const id = deps.slides()[deps.currentSlide()]?.id;
		const waits =
			id !== undefined &&
			unread.has(id) &&
			deps.viewing() &&
			(typeof document === 'undefined' || document.visibilityState !== 'hidden');
		if (dwell && (!waits || dwell.id !== id)) stopDwell();
		if (!waits || dwell) return;
		dwell = {
			id,
			timer: setTimeout(() => {
				dwell = undefined;
				markSeen((slide) => slide.id === id);
			}, SLIDE_SEEN_DWELL_MS),
		};
	};

	const show = (): void => {
		publishState();
		watchCurrent();
	};

	const markSeen = (which: (slide: RoomSlideFingerprint) => boolean): boolean => {
		const found = slides.filter((slide) => unread.has(slide.id) && which(slide));
		if (found.length === 0) return false;
		remember(found.flatMap(codesOf));
		findUnread();
		show();
		return true;
	};

	const compare = async (): Promise<void> => {
		timer = undefined;
		const current = room;
		if (!current) return;
		if (comparing) {
			again = true;
			return;
		}
		comparing = true;
		try {
			const doc = current.doc as YDocLike;
			const fromRoom = touched;
			touched = new Set();
			const next = fingerprintRoomSlides(doc);
			// Before the room has arrived there is nothing to compare.
			if (next.length === 0) return;
			const visit = code('ooxml-slides', current.roomKey);
			const wanted = [visit, ...next.flatMap(codesOf)].filter((each) => !asked.has(each));
			const found = wanted.length > 0 ? await store().read(wanted) : [];
			if (room !== current) return;
			for (const each of wanted) asked.add(each);
			for (const each of found) known.add(each);
			slides = next;
			if (!established) {
				// A first visit, or another deck under the same room name.
				const seenBefore = known.has(visit) && next.some(({ id }) => known.has(slideCode(id)));
				if (!seenBefore) remember(next.flatMap(codesOf));
				remember([visit]);
				established = true;
			} else {
				const own = next.filter(
					(slide) =>
						previous.get(slide.id) !== combined(slide) &&
						!fromRoom.has(slide.id) &&
						!unread.has(slide.id),
				);
				remember(own.flatMap(codesOf));
				// Only what no note covers yet: most were noted as they were made.
				const unnoted = own.filter((slide) => slideAuthor(doc, slide) === undefined);
				if (current.canWrite) noteSlideAuthor(doc, unnoted, current.userName, AUTHOR_ORIGIN);
			}
			previous = new Map(next.map((slide) => [slide.id, combined(slide)]));
			findUnread();
			show();
		} catch {
			// The store of the host failed: nothing is marked until it answers.
			if (room === current) schedule(RETRY_MS);
		} finally {
			comparing = false;
			if (again) {
				again = false;
				schedule();
			}
		}
	};

	function schedule(wait = COMPARE_MS): void {
		if (!disposed) timer ??= setTimeout(() => void compare(), wait);
	}

	const leave = (): void => {
		detach?.();
		detach = undefined;
		room = undefined;
		if (timer !== undefined) clearTimeout(timer);
		timer = undefined;
		stopDwell();
		known = new Set();
		asked = new Set();
		touched = new Set();
		unread = new Map();
		previous = new Map();
		slides = [];
		established = false;
		published = '';
		publish(undefined);
	};

	/**
	 * Names this person on the slides they just changed, in the same tick: a later write could
	 * come after their right to edit was taken away.
	 */
	const noteOwn = (next: SharedSlideRoom, ids: ReadonlySet<string>): void => {
		if (disposed || room !== next || !established) return;
		const doc = next.doc as YDocLike;
		const changed = fingerprintRoomSlides(doc).filter(({ id }) => ids.has(id) && !unread.has(id));
		noteSlideAuthor(doc, changed, next.userName, AUTHOR_ORIGIN);
	};

	const enter = (next: SharedSlideRoom): void => {
		room = next;
		const doc = next.doc as YDocLike;
		const array = doc.getArray(YDOC_SLIDES_KEY);
		let mine: Set<string> | undefined;
		const onSlides: YDeepObserver = (events, transaction) => {
			if ((transaction as { local?: boolean } | undefined)?.local === false) {
				for (const id of slideIdsOfEvents(doc, events)) touched.add(id);
			} else if (next.canWrite) {
				if (!mine) {
					mine = new Set();
					queueMicrotask(() => {
						const ids = mine!;
						mine = undefined;
						noteOwn(next, ids);
					});
				}
				for (const id of slideIdsOfEvents(doc, events)) mine.add(id);
			}
			schedule();
		};
		array.observeDeep(onSlides);
		// A picture's bytes arrive after the slide; who changed it, after the change.
		const maps = [doc.getMap('pptx:media'), doc.getMap(YDOC_CHANGES_KEY)] as Observable[];
		const onMaps = (): void => schedule();
		for (const map of maps) map.observe?.(onMaps);
		detach = () => {
			array.unobserveDeep(onSlides);
			for (const map of maps) map.unobserve?.(onMaps);
		};
		schedule();
	};

	const onVisibility = (): void => watchCurrent();
	if (typeof document !== 'undefined') {
		document.addEventListener('visibilitychange', onVisibility);
	}
	const unsubscribe = kept.subscribe?.((keys) => {
		if (disposed || !room) return;
		for (const key of keys) known.add(key);
		findUnread();
		show();
	});

	self = {
		sync() {
			const open = sharedSlideRooms();
			if (!room || !open.includes(room)) {
				const docs = roomsOfDeck(deps.slides());
				const next = open.find(({ doc }) => docs.includes(doc));
				if (room) leave();
				if (next) enter(next);
			}
			if (room) stopWaiting();
			else waitFor(open);
			show();
		},
		markAllRead: () => markSeen(() => true),
		dispose() {
			disposed = true;
			stopWaiting();
			leave();
			unsubscribe?.();
			if (typeof document !== 'undefined') {
				document.removeEventListener('visibilitychange', onVisibility);
			}
		},
	};
	return self;
}
