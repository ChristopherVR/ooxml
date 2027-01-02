/**
 * The Find and Replace bar's actions over a host's store, for {@link FindReplaceSession}.
 *
 * Each action is a transition of `reduceFindReplaceSession` plus what the host has to do about it:
 * commit replaced slides, and show the current match. DOM-free and framework-free.
 */
import type { PptxSlide } from 'ooxml-core/pptx';

import { isPendingSlide } from './controller/progressive-deck-controller';
import type { ProgressiveDeckController } from './controller/progressive-deck-controller';
import { applyFindReplacements } from './find-replace';
import {
	findReplaceTarget,
	planFindReplace,
	reduceFindReplaceSession,
} from './find-replace-session';
import type {
	FindReplaceScope,
	FindReplaceSearchChange,
	FindReplaceSession,
	FindReplaceSessionEvent,
	FindReplaceTarget,
} from './find-replace-session';

/** How often, and how many times, a Replace All whose turn has come looks for the last slides. */
const SHOWN_WAIT_MS = 50;
const SHOWN_WAITS = 60;

/** Where a host keeps its session. `get` must return what the last `set` stored. */
export interface FindReplaceSessionStore {
	get(): FindReplaceSession;
	set(next: FindReplaceSession): void;
}

/** What the actions read from and do to the host. */
export interface FindReplaceSessionHost {
	/** The slides as they are now. */
	slides(): readonly PptxSlide[];
	/** Commit replaced slides as one undoable edit (history, dirty flag). */
	commit(slides: readonly PptxSlide[], scope: FindReplaceScope): void;
	/** Show a match: go to its slide and select its element (or nothing, for `null`). */
	navigate(target: FindReplaceTarget): void;
	/**
	 * The controller of a deck that opened before all of it had parsed. Replace All waits for it, in
	 * line with the other commands that do; without it, Replace All is refused until every slide is
	 * there.
	 */
	progressiveDeck?():
		| Pick<ProgressiveDeckController, 'whenComplete' | 'isWaiting'>
		| null
		| undefined;
	/** Whether the deck may be changed when a waiting Replace All runs. Yes without it. */
	canReplace?(): boolean;
}

/** A host's bar actions, each one a transition plus what the host has to do about it. */
export interface FindReplaceSessionActions {
	/** Search with the change applied (a new query, a toggled scope) or, with none, again. */
	search(change?: FindReplaceSearchChange): void;
	setReplacement(replacement: string): void;
	next(): void;
	previous(): void;
	/** Replace the current match; returns how many replacements landed (0 when refused). */
	replaceCurrent(): number;
	/**
	 * Replace every match. While slides are still arriving, or other commands still wait, it returns
	 * 0 and runs by itself in its turn, once and as one step; see
	 * `FindReplaceSession.replaceAllWaiting`. It lapses when the query, the scopes or the replacement
	 * change or the bar closes. When the deck has become read-only or did not load, it does not run
	 * and the session says so (`replaceAllMissed`).
	 */
	replaceAll(): number;
	/** Take back a Replace All that waits. */
	cancelReplaceAll(): void;
	/** The bar's Replace All button: {@link replaceAll}, or take back the one that waits. */
	pressReplaceAll(): void;
	/**
	 * Tell the session the host's slides changed. It searches again after a replace, and searches
	 * the slides that have arrived; an ordinary edit leaves the matches alone.
	 */
	slidesChanged(): void;
	close(): void;
}

/**
 * The bar's actions over a host's store. A search, Next, Previous and the search after a replace
 * show the current match through `host.navigate`. After a commit the actions read `host.slides()`
 * again: a host whose state updates synchronously is searched again at once, and one that updates
 * later (React) calls {@link FindReplaceSessionActions.slidesChanged} when its slides land.
 */
export function findReplaceSessionActions(
	store: FindReplaceSessionStore,
	host: FindReplaceSessionHost,
): FindReplaceSessionActions {
	/** The Replace All that waits for the deck. */
	let waiting: AbortController | undefined;
	/** Apply one event; true when it changed the session. */
	const apply = (event: FindReplaceSessionEvent): boolean => {
		const current = store.get();
		const next = reduceFindReplaceSession(current, event);
		if (next !== current) {
			store.set(next);
		}
		if (!next.replaceAllWaiting && waiting) {
			waiting.abort();
			waiting = undefined;
		}
		return next !== current;
	};
	const show = (): void => {
		const target = findReplaceTarget(store.get());
		if (target) {
			host.navigate(target);
		}
	};
	const step = (direction: 1 | -1): void => {
		// A lone match stays current, and is shown again.
		apply({ type: 'step', direction });
		show();
	};
	const cancelReplaceAll = (): void => {
		apply({ type: 'replaceAllWaiting', waiting: false });
	};
	const slidesChanged = (): void => {
		const { pendingRefind } = store.get();
		const changed = apply({ type: 'slidesChanged', slides: host.slides() });
		// Arriving slides only add matches: the user stays where they are.
		if (changed && pendingRefind && !pendingRefind.quiet) {
			show();
		}
	};
	const replace = (scope: FindReplaceScope, quiet = false): number => {
		const slides = host.slides();
		const plan = planFindReplace(store.get(), slides, scope);
		if (!plan) {
			return 0;
		}
		const result = applyFindReplacements(slides, plan.matches, plan.replacement);
		if (result.replacements === 0) {
			return 0;
		}
		host.commit(result.slides, scope);
		apply({ type: 'replaced', plan, slides, quiet });
		slidesChanged();
		return result.replacements;
	};
	/** The waiting Replace All, in its turn. False when it could not run. */
	const runWaiting = async (request: AbortController): Promise<boolean> => {
		// A host can show the last slides a little after the load has finished.
		for (let wait = 0; host.slides().some(isPendingSlide) && wait < SHOWN_WAITS; wait++) {
			await new Promise((resolve) => setTimeout(resolve, SHOWN_WAIT_MS));
			if (waiting !== request) {
				return false;
			}
		}
		if (host.canReplace?.() === false || host.slides().some(isPendingSlide)) {
			return false;
		}
		replace('all', true);
		return true;
	};
	const replaceAll = (): number => {
		const deck = host.progressiveDeck?.();
		// While a long deck still parses, Replace All would reach only the slides read so far.
		if (!host.slides().some(isPendingSlide) && !deck?.isWaiting()) {
			return replace('all');
		}
		if (waiting || !deck) {
			return 0;
		}
		const request = new AbortController();
		waiting = request;
		apply({ type: 'replaceAllWaiting', waiting: true });
		const end = (ran: boolean): void => {
			if (waiting === request) {
				waiting = undefined;
				apply({ type: 'replaceAllWaiting', waiting: false, missed: !ran });
			}
		};
		deck
			.whenComplete(async () => end(await runWaiting(request)), {
				edit: true,
				signal: request.signal,
			})
			.catch(() => end(false));
		return 0;
	};
	return {
		search: (change = {}) => {
			apply({ type: 'search', slides: host.slides(), ...change });
			show();
		},
		setReplacement: (replacement) => {
			apply({ type: 'setReplacement', replacement });
		},
		next: () => step(1),
		previous: () => step(-1),
		replaceCurrent: () => replace('current'),
		replaceAll,
		cancelReplaceAll,
		pressReplaceAll: () => {
			if (store.get().replaceAllWaiting) {
				cancelReplaceAll();
			} else {
				replaceAll();
			}
		},
		slidesChanged,
		close: () => {
			apply({ type: 'close' });
		},
	};
}
