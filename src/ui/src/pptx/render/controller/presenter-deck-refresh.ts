/**
 * Brings a changed deck to the audience window of a running show, as Keep Slides Updated needs.
 *
 * The audience shows its own copy of the deck, so it cannot follow a change by itself. The
 * presenter stores the deck again, announces it, and goes on naming slides by their place in the
 * deck the audience still has. The audience gets the new one ready behind the slide on screen and
 * says so; the next snapshot counts in the new deck, and the audience changes over with it. At no
 * moment does it show another slide than the presenter does.
 *
 * @module render/controller/presenter-deck-refresh
 */
import type { PresentationSnapshot } from '../presentation-session-types';

/** A slide, by the `id` that stays the same when others are added, removed or moved. */
export type DeckSlideIds = readonly { readonly id: string }[];

/** An audience that says nothing for so long is not waited for: it may show a page of the host. */
const ANSWER_MS = 15_000;

export interface PresenterDeckRefreshDeps {
	/** Stores the deck as it is now; false when there is none to store. */
	store(revision: number): Promise<boolean>;
	announce(revision: number): void;
	/** Sends the current snapshot. */
	publish(): void;
	failed(error: unknown): void;
}

export interface PresenterDeckRefresh {
	/** A new audience window is opened with the deck as it is now, stored when `ready` is done. */
	start(ready: Promise<unknown>): void;
	stop(): void;
	/** The deck changed from `before` to `now`. */
	changed(before: DeckSlideIds, now: DeckSlideIds): void;
	/** The audience page loaded, with what is stored. */
	audienceLoaded(): void;
	/** The audience has that deck ready. */
	audienceReady(revision: number): void;
	/** The snapshot as the audience has to read it. */
	toAudience(snapshot: PresentationSnapshot): PresentationSnapshot;
}

/**
 * The place in `audience` of the slide at `index` of `now`; for a slide the audience does not have
 * yet, that of the nearest one before it which it has.
 */
export function audienceSlideIndex(
	now: readonly string[],
	audience: readonly string[],
	index: number,
): number {
	for (let at = Math.min(index, now.length - 1); at >= 0; at -= 1) {
		const found = audience.indexOf(now[at]!);
		if (found >= 0) return found;
	}
	return 0;
}

export function createPresenterDeckRefresh(deps: PresenterDeckRefreshDeps): PresenterDeckRefresh {
	/** One per audience window; a newer one ends everything under way for the last. */
	let session: { ready: Promise<unknown> } | undefined;
	/** The slides by revision, from the one the audience shows on; 0 is what it was opened with. */
	const decks = new Map<number, readonly string[]>();
	let revision = 0;
	let stored = 0;
	let shown = 0;
	let isRunning = false;
	let answered: (() => void) | undefined;

	const reset = (next: typeof session): void => {
		session = next;
		decks.clear();
		revision = stored = shown = 0;
		answered?.();
	};
	const answer = (): Promise<void> =>
		new Promise((resolve) => {
			const timer = setTimeout(resolve, ANSWER_MS);
			answered = () => {
				clearTimeout(timer);
				answered = undefined;
				resolve();
			};
		});

	async function run(): Promise<void> {
		if (isRunning) return;
		isRunning = true;
		let next = 0;
		try {
			while (stored < revision) {
				const own = session;
				if (!own) return;
				next = revision;
				// Stored earlier, it would be written over with what the window was opened with.
				await own.ready;
				if (session !== own) continue;
				// Several changes at once are one.
				if (next !== revision) continue;
				const isStored = await deps.store(next);
				if (session !== own) continue;
				if (!isStored) return;
				// Changed again meanwhile: it may hold either, and nobody is told of it.
				if (next !== revision) continue;
				stored = next;
				const said = answer();
				deps.announce(next);
				// It reads the store now, which must not change under it.
				await said;
			}
		} catch (error) {
			// The audience keeps the deck it has, and the next change tries again.
			deps.failed(error);
		} finally {
			isRunning = false;
		}
		// Changed again while it failed.
		if (session && next && next < revision && stored < revision) void run();
	}

	return {
		start: (ready) => reset({ ready: ready.catch(() => undefined) }),
		stop: () => reset(undefined),
		changed(before, now) {
			if (!session) return;
			if (!decks.has(revision))
				decks.set(
					revision,
					before.map(({ id }) => id),
				);
			revision += 1;
			decks.set(
				revision,
				now.map(({ id }) => id),
			);
			void run();
		},
		audienceLoaded() {
			if (!stored) return;
			// It may have read the store right before that: told again, it is sure to have it.
			shown = stored;
			deps.announce(stored);
		},
		audienceReady(ready) {
			// Of an older one the audience lets go when it hears of the newest, and never shows it.
			if (!session || ready !== stored) return;
			shown = ready;
			for (const known of decks.keys()) if (known < ready) decks.delete(known);
			deps.publish();
			if (ready === stored) answered?.();
		},
		toAudience(snapshot) {
			if (!revision) return snapshot;
			const now = decks.get(revision)!;
			const audience = decks.get(shown)!;
			if (now === audience) return { ...snapshot, deckRevision: shown };
			const place = (index: number) => audienceSlideIndex(now, audience, index);
			return {
				...snapshot,
				deckRevision: shown,
				slideIndex: place(snapshot.slideIndex),
				...(snapshot.inkStrokes && {
					inkStrokes: snapshot.inkStrokes
						.filter(({ slideIndex }) => audience.includes(now[slideIndex] ?? ''))
						.map((stroke) => ({ ...stroke, slideIndex: place(stroke.slideIndex) })),
				}),
			};
		},
	};
}
