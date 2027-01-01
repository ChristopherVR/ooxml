/**
 * Editing a deck while the rest of it parses: the rules every binding follows
 * after a progressive open, as one headless controller.
 *
 * The parser delivers slides in presentation order (`onSlideLoaded`). A
 * binding that mounts the editor before the last one arrives stands each
 * unparsed slide in as a placeholder (`pendingSlide`) and reports every
 * arrival here. The rules that keep that safe:
 *
 * 1. An arrival only ever replaces its own placeholder, found by its stable
 *    load key, never a parsed slide, so no edit is overwritten. Slides the
 *    user moved keep their new position; a placeholder the user deleted stays
 *    deleted (and comes back filled if the deletion is undone).
 * 2. Edits to one slide run as soon as that slide is parsed. An edit aimed at
 *    a placeholder is blocked, never applied to a stale or empty model.
 * 3. Moving or deleting slides runs at once: placeholders move with the deck.
 *    Copying, duplicating or changing a slide needs its content, so a command
 *    that would leave a changed or copied placeholder in the deck is refused
 *    whole (`acceptSlides`): it never lands on only the slides parsed so far.
 * 4. Save, export and print wait until every slide is parsed and then run in the
 *    order they were asked for. The status shows the parse progress meanwhile.
 *    Commands that change deck-wide parts (theme, slide size, masters,
 *    replace all) are unavailable until then, and a collaboration room is
 *    joined only then. Sections, custom shows, the presentation, view and
 *    document properties and the recent colours are read before the slides:
 *    a binding installs them when the deck opens, the user may change them at
 *    once, and the finished load leaves them alone.
 * 5. Undo and redo restore snapshots taken while slides were pending; every
 *    restored slide list goes through `fillPendingSlides`, so a snapshot never
 *    brings a placeholder back over an arrived slide.
 * 6. Search covers the parsed slides and reports its coverage; a binding reruns
 *    it when the coverage grows. A slide show starts from parsed slides and waits
 *    at the first placeholder it reaches.
 * 7. A failed or superseded load drops the queue (nothing runs on a partial
 *    deck). A binding empties an editor nobody has touched. When the user had
 *    edited the deck it keeps the slides, undo steps and unsaved state (`keep`)
 *    and stays in its loading state, so save, autosave, export and rooms stay
 *    shut: the slides can only be written to a copy that says it is incomplete.
 *
 * @module render/controller/progressive-deck-controller
 */
import type { PptxSlide } from 'ooxml-core/pptx';

import { createControllerStore, type PptxController } from './controller';

const PENDING_PREFIX = 'pptx-pending-slide:';

/** Marks a placeholder as plain data, so a copy given a new id is still recognised as one. */
interface PendingSlide extends PptxSlide {
	pendingLoadIndex: number;
	/** The load failed: this slide never comes. */
	missing?: true;
}

/** What the deck says of a slide before it is parsed: its ids and its section. */
export type PendingSlideOutline = Partial<
	Pick<PptxSlide, 'rId' | 'slideId' | 'sectionId' | 'sectionName'>
>;

/** A stand-in for the unparsed slide at load position `index`. */
export function pendingSlide(index: number, outline: PendingSlideOutline = {}): PptxSlide {
	const slide: PendingSlide = {
		rId: '',
		...outline,
		id: `${PENDING_PREFIX}${index}`,
		slideNumber: index + 1,
		elements: [],
		pendingLoadIndex: index,
	};
	return slide;
}

/** After a failed load: a slide show skips the slides that never came, and the rail says so. */
export function markMissingSlides(slides: readonly PptxSlide[]): PptxSlide[] {
	return slides.map((slide) =>
		isPendingSlide(slide) ? Object.assign({ ...slide, hidden: true }, { missing: true }) : slide,
	);
}

/** The load position a placeholder stands in for, or `undefined` for a parsed slide. */
export function pendingSlideIndex(slide: Pick<PptxSlide, 'id'> | undefined): number | undefined {
	if (!slide?.id.startsWith(PENDING_PREFIX)) return undefined;
	const index = Number(slide.id.slice(PENDING_PREFIX.length));
	return Number.isSafeInteger(index) && index >= 0 ? index : undefined;
}

/** Whether the slide is still a placeholder. */
export function isPendingSlide(slide: Pick<PptxSlide, 'id'> | undefined): boolean {
	return pendingSlideIndex(slide) !== undefined;
}

/** The keys a placeholder is made of; anything else on one is a change made to it. */
const PENDING_KEYS: ReadonlySet<string> = new Set([
	'id',
	'rId',
	'slideNumber',
	'elements',
	'pendingLoadIndex',
	'slideId',
	'missing',
	// A section is changed for a slide that has not arrived as for any other: the change moves
	// onto the slide when it does.
	'sectionId',
	'sectionName',
]);

/**
 * Whether every placeholder in `slides` is as `pendingSlide` made it and stands there once. A
 * changed one means an operation wrote to a slide nobody has seen (its change would vanish when
 * the slide arrives), and a second one, or one under another id, that it copied such a slide.
 */
export function pendingSlidesIntact(slides: readonly PptxSlide[]): boolean {
	const seen = new Set<number>();
	for (const slide of slides) {
		const marked = (slide as Partial<PendingSlide>).pendingLoadIndex;
		const index = pendingSlideIndex(slide);
		if (marked === undefined && index === undefined) continue;
		if (index === undefined || marked !== index || seen.has(index)) return false;
		if (slide.elements.length > 0) return false;
		const { missing } = slide as Partial<PendingSlide>;
		// Also a key without a value: clearing the background of a slide nobody has seen would vanish.
		for (const key of Object.keys(slide)) {
			if (!PENDING_KEYS.has(key) && !(missing && key === 'hidden')) return false;
		}
		seen.add(index);
	}
	return true;
}

/**
 * Bring a slide list up to date with the finished load: placeholders are filled, those the parser
 * skipped (a slide part missing from the package) are dropped, as `load()` drops them, and each
 * loaded slide gets the compatibility warnings `load()` attached to it.
 */
export function settlePendingSlides(
	slides: readonly PptxSlide[],
	arrived: ReadonlyMap<number, PptxSlide>,
	loaded: readonly Pick<PptxSlide, 'id' | 'warnings'>[],
): PptxSlide[] {
	const warnings = new Map(loaded.map((slide) => [slide.id, slide.warnings]));
	return fillPendingSlides(slides, arrived).flatMap((slide) => {
		if (isPendingSlide(slide)) return [];
		const found = warnings.get(slide.id);
		return found ? [{ ...slide, warnings: found }] : [slide];
	});
}

/** Replace every placeholder whose slide has arrived; the same array when none has. */
export function fillPendingSlides(
	slides: readonly PptxSlide[],
	arrived: ReadonlyMap<number, PptxSlide>,
): readonly PptxSlide[] {
	let changed = false;
	const next = slides.map((slide) => {
		const index = pendingSlideIndex(slide);
		const filled = index === undefined ? undefined : arrived.get(index);
		if (!filled) return slide;
		changed = true;
		// A deck reordered, shortened or divided into other sections meanwhile has already changed
		// the placeholder.
		const { slideNumber } = slide;
		const { sectionId, sectionName } = 'sectionId' in slide ? slide : filled;
		return filled.slideNumber === slideNumber &&
			filled.sectionId === sectionId &&
			filled.sectionName === sectionName
			? filled
			: { ...filled, slideNumber, sectionId, sectionName };
	});
	return changed ? next : slides;
}

/** An operation a binding asks about while the deck parses. */
export type ProgressiveOperation =
	| { kind: 'editSlide'; slide: Pick<PptxSlide, 'id'> | undefined }
	| { kind: 'arrangeSlides' }
	| { kind: 'copySlides'; slides: readonly (Pick<PptxSlide, 'id'> | undefined)[] }
	| { kind: 'deck' };

/** `run` now, `queue` until the deck has parsed, or `block` (the target is not parsed). */
export type ProgressiveDecision = 'run' | 'queue' | 'block';

/** Decide an operation by the rules in the module note. */
export function decideProgressiveOperation(
	operation: ProgressiveOperation,
	complete: boolean,
): ProgressiveDecision {
	if (complete) return 'run';
	switch (operation.kind) {
		case 'editSlide':
			return operation.slide && !isPendingSlide(operation.slide) ? 'run' : 'block';
		case 'arrangeSlides':
			return 'run';
		case 'copySlides':
			return operation.slides.every((slide) => slide && !isPendingSlide(slide)) ? 'run' : 'queue';
		case 'deck':
			return 'queue';
	}
}

/** The slides a search can read now, with their positions, and how much of the deck that is. */
export function progressiveSearchScope(slides: readonly PptxSlide[]) {
	const parsed = slides.flatMap((slide, index) =>
		isPendingSlide(slide) ? [] : [{ slide, index }],
	);
	return { slides: parsed, searched: parsed.length, total: slides.length };
}

/** Whether a slide show may step to `index` now, or waits for that slide to parse. */
export function progressiveShowStep(
	slides: readonly PptxSlide[],
	index: number,
): 'ready' | 'wait' | 'end' {
	const slide = slides[index];
	if (!slide) return 'end';
	return isPendingSlide(slide) ? 'wait' : 'ready';
}

export interface ProgressiveDeckState {
	/** Slides the parser has delivered. */
	parsed: number;
	/** Slides in the deck. */
	total: number;
	/** Every slide has parsed and the load finished. */
	complete: boolean;
	/** The load failed or was superseded: queued work was dropped. */
	failed: boolean;
	/** The load failed, but the user had edited the deck, so the slides that came stay open. */
	kept: boolean;
	/** Whole-deck operations waiting for the parse, for the status text. */
	queued: number;
	/** Commands refused because they reached slides that had not parsed (see `acceptSlides`). */
	refused: number;
}

export interface ProgressiveDeckController extends PptxController<ProgressiveDeckState> {
	/** The slides that have arrived, by load position (for `fillPendingSlides`). */
	readonly arrived: ReadonlyMap<number, PptxSlide>;
	/**
	 * The slides to install when an operation asks for `next`: `next` itself, or `current` when
	 * it changed or copied a placeholder. Placeholders of slides that have arrived meanwhile
	 * are filled, so a list computed before they arrived never empties them. Every write to the deck's slides goes through this until the load finished.
	 */
	acceptSlides(current: PptxSlide[], next: PptxSlide[]): PptxSlide[];
	/** Record a parsed slide (from `onSlideLoaded`). */
	arrive(index: number, slide: PptxSlide): void;
	/** The load finished: run the queue in order. */
	finish(): void;
	/** The load failed or was superseded: drop the queue. */
	fail(): void;
	/**
	 * The load failed after the user had edited the deck: the slides stay open, and nothing saves
	 * over the file. `release` frees what the open slides still need, once `drop` closes the deck.
	 */
	keep(release: () => void): void;
	/** Another deck replaces this one, or the viewer goes: fail, and free what a kept deck held. */
	drop(): void;
	/** Run `task` now when the deck is complete, else when it completes. */
	whenComplete<T>(task: () => T | Promise<T>): Promise<T>;
}

const unfinished = () => new Error('The presentation did not finish loading.');

/** One controller per load; create it with the slide count `onSlideLoaded` reports. */
export function createProgressiveDeckController(
	total: number,
	changed?: () => void,
): ProgressiveDeckController {
	const store = createControllerStore<ProgressiveDeckState>({
		parsed: 0,
		total,
		complete: total === 0,
		failed: false,
		kept: false,
		queued: 0,
		refused: 0,
	});
	let releaseKept: (() => void) | undefined;
	const arrived = new Map<number, PptxSlide>();
	let queue: Array<{ run: () => void; drop: (error: Error) => void }> = [];
	const drain = () => {
		const tasks = queue;
		queue = [];
		return tasks;
	};
	const fail = (kept: boolean) => {
		const state = store.getSnapshot();
		if (state.complete || state.failed) return;
		const tasks = drain();
		store.set({ ...state, failed: true, kept, queued: 0, refused: 0 });
		for (const task of tasks) task.drop(unfinished());
	};
	return {
		getSnapshot: store.getSnapshot,
		subscribe: store.subscribe,
		arrived,
		acceptSlides(current, next) {
			const state = store.getSnapshot();
			if (pendingSlidesIntact(next)) {
				if (current !== next && !state.complete) changed?.();
				return fillPendingSlides(next, arrived) as PptxSlide[];
			}
			store.set({ ...state, refused: state.refused + 1 });
			return current;
		},
		arrive(index, slide) {
			const state = store.getSnapshot();
			if (state.complete || state.failed || index < 0 || index >= state.total) return;
			if (arrived.has(index)) return;
			arrived.set(index, slide);
			store.set({ ...state, parsed: arrived.size });
		},
		finish() {
			const state = store.getSnapshot();
			if (state.complete || state.failed) return;
			const tasks = drain();
			store.set({ ...state, complete: true, queued: 0 });
			for (const task of tasks) task.run();
		},
		fail: () => fail(false),
		keep(release) {
			const { complete, failed } = store.getSnapshot();
			if (complete || failed) {
				release();
				return;
			}
			releaseKept = release;
			fail(true);
		},
		drop() {
			fail(false);
			const state = store.getSnapshot();
			if (state.kept) store.set({ ...state, kept: false });
			releaseKept?.();
			releaseKept = undefined;
		},
		whenComplete(task) {
			const state = store.getSnapshot();
			if (state.complete) return Promise.resolve().then(task);
			if (state.failed) return Promise.reject(unfinished());
			return new Promise((resolve, reject) => {
				queue.push({
					run: () => {
						Promise.resolve().then(task).then(resolve, reject);
					},
					drop: reject,
				});
				store.set({ ...store.getSnapshot(), queued: queue.length });
			});
		},
	};
}
