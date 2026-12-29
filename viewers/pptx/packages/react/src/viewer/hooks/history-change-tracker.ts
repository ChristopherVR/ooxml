import { slideMastersEdited } from 'ooxml-ui/pptx';
import type { EditorHistoryController, HistorySelection } from 'ooxml-ui/pptx';
import type {
	PptxElement,
	PptxSection,
	PptxSlide,
	PptxSlideMaster,
	PptxTheme,
} from 'pptx-viewer-core';

import type { CanvasSize, EditorHistorySnapshot, HistoryAuxiliaryMasters } from '../types';
import { cloneHistorySnapshot, cloneSlide } from '../utils/clone';
import {
	differsOnlyInMasterSet,
	recordExplicitSlideUpdate,
	serializeHistoryDocument,
} from './explicit-slide-history';

/** The document as one render shows it, with the counters that announce committed edits. */
export interface RenderedDocument {
	readonly slides: PptxSlide[];
	readonly sections: PptxSection[] | undefined;
	readonly activeSlideIndex: number;
	readonly canvasSize: CanvasSize;
	readonly templates: Record<string, PptxElement[]>;
	readonly theme: PptxTheme | undefined;
	readonly slideMasters: readonly PptxSlideMaster[] | undefined;
	/** Whole, immutable values: an edit replaces one, so they are compared by identity. */
	readonly auxiliaryMasters: HistoryAuxiliaryMasters;
	/** Bumped by every `markDirty()`, i.e. by every local edit-commit choke point. */
	readonly editNonce: number;
	/** Bumped by a pointer interaction that ended, and by a run deferred behind one. */
	readonly pointerKey: string;
	/** A deep copy of the document. */
	readonly snapshot: () => EditorHistorySnapshot;
}

export interface HistoryChangeTrackerOptions {
	/** What was selected before the change about to be recorded. */
	selectionBefore?: () => HistorySelection | undefined;
	history: EditorHistoryController<EditorHistorySnapshot>;
	/** A recorded change: the deck differs from what was last loaded or saved. */
	onDirty: () => void;
}

/**
 * Turns changes of the rendered deck into undo steps.
 *
 * React learns of an edit after the fact: an effect compares the deck on screen with the baseline
 * (the last state the history knows) and records the baseline when they differ. That effect can run
 * later than the next key press: after paint, or not before a pointer is released. So `settle` runs
 * the same comparison on demand, and Undo and Redo call it first; whatever is on screen is then a
 * step of its own before the stack moves.
 *
 * After an undo, redo or explicit commit the baseline is ahead of the screen until React renders
 * it. The edit nonce tells the renders apart: one with a lower nonce is stale and is ignored, the
 * one with that nonce shows the baseline, and a higher nonce carries a further edit.
 */
export class HistoryChangeTracker {
	readonly #history: EditorHistoryController<EditorHistorySnapshot>;
	readonly #onDirty: () => void;
	readonly #selectionBefore: HistoryChangeTrackerOptions['selectionBefore'];
	#baseline: EditorHistorySnapshot | null = null;
	#serialized = '';
	/**
	 * Set while the baseline is ahead of the screen: renders below `nonce` are stale. With `shown`
	 * the render of that nonce is the baseline; otherwise it is examined like any other.
	 */
	#ahead: { nonce: number; shown: boolean } | null = null;
	/** The edit nonce of the last examined render. */
	#seenNonce = 0;
	/** Cheap structural hash of the last examined render; see {@link gateOf}. */
	#gate = '';
	/** The document objects last examined, so a slide change costs no deep comparison. */
	#examined: { key: string; document: RenderedDocument } | null = null;

	constructor(options: HistoryChangeTrackerOptions) {
		this.#history = options.history;
		this.#onDirty = options.onDirty;
		this.#selectionBefore = options.selectionBefore;
	}

	/** `document` was rendered before the last undo, redo or commit reached the screen. */
	#isStale(document: RenderedDocument): boolean {
		return this.#ahead !== null && document.editNonce < this.#ahead.nonce;
	}

	/**
	 * A render was committed. Returns false when it needs no examination: it is stale, or it only
	 * puts the baseline on screen.
	 */
	arrived(document: RenderedDocument): boolean {
		if (this.#isStale(document)) {
			return false;
		}
		const showsBaseline = Boolean(this.#ahead?.shown) && document.editNonce === this.#ahead?.nonce;
		this.#ahead = null;
		if (showsBaseline) {
			this.#gate = gateOf(document);
			this.#seenNonce = document.editNonce;
			this.#examined = null;
		}
		return !showsBaseline;
	}

	/** Record `document` as a change if it differs from the baseline; `quiet` reports no edit. */
	examine(document: RenderedDocument, quiet = false): void {
		const gate = gateOf(document);
		this.#seenNonce = document.editNonce;
		this.#adoptNewMasters(document.auxiliaryMasters);
		const mastersEdited = this.#mastersEdited(document);
		if (gate === this.#gate && !mastersEdited) {
			return;
		}
		this.#gate = gate;
		const key = `${document.pointerKey}|${document.editNonce}|${document.canvasSize.width}x${document.canvasSize.height}`;
		const examined = this.#examined;
		this.#examined = { key, document };
		if (examined?.key === key && sameDocumentObjects(examined.document, document)) {
			// Only the slide index moved: skip cloning and serializing the deck,
			// which made every slide change cost time in proportion to the deck.
			this.#moveTo(document.activeSlideIndex);
			return;
		}

		const snapshot = document.snapshot();
		// Document only: see `serializeHistoryDocument`. A slide selection reaches here (the gate
		// deliberately still lets it through, so it cannot swallow a same-tick edit) and stops on
		// this comparison instead of being reported as a mutation.
		const serialized = serializeHistoryDocument(snapshot);
		if (serialized === this.#serialized && !mastersEdited) {
			// Only the view moved: no dirty flag, no undo entry.
			this.#moveTo(snapshot.activeSlideIndex);
			return;
		}
		const previous = this.#baseline;
		// Both snapshots are already isolated from live state; transfer ownership.
		this.#baseline = snapshot;
		this.#serialized = serialized;
		// A master added or removed with nothing else changed is no undo step either: the
		// snapshot only records which masters exist because each one's theme part is recorded.
		// The first snapshot after a load is the baseline itself and reports nothing.
		if (!previous || (!mastersEdited && differsOnlyInMasterSet(previous, snapshot))) {
			return;
		}
		// The deck genuinely differs, which is the strongest "this document is dirty" signal there
		// is: it is true even for an edit path that forgot to call `markDirty()`.
		if (!quiet) {
			this.#onDirty();
		}
		this.#history.record(previous, previous.actionLabel, this.#selectionBefore?.());
	}

	/**
	 * Record every change made so far, on screen or only queued for it, and return the document as
	 * it is now. `document` is the last committed render, `liveSlides` the logical deck, which may
	 * be ahead of it, and `editNonce` the number of edits committed so far.
	 */
	settle(
		document: RenderedDocument,
		liveSlides: PptxSlide[] | undefined,
		editNonce: number,
	): RenderedDocument {
		const now = this.current(document, liveSlides, editNonce);
		// Until the render of an undo was seen, only a later edit can differ from the baseline.
		if (this.#ahead?.shown && editNonce === this.#ahead.nonce) {
			return now;
		}
		this.examine(now);
		if (editNonce > document.editNonce) {
			// The render on its way may carry more than the slides, so it is still examined.
			this.#ahead = { nonce: editNonce, shown: false };
			this.#gate = '';
			this.#examined = null;
		}
		return now;
	}

	/**
	 * A save landed: the deck as it is now is the baseline. An edit that was still waiting to be
	 * recorded is recorded first, without reporting the saved document as changed.
	 */
	saved(document: RenderedDocument, liveSlides: PptxSlide[] | undefined, editNonce: number): void {
		const now = this.current(document, liveSlides, editNonce);
		if (editNonce > this.#seenNonce && !this.#ahead?.shown) {
			this.examine(now, true);
		}
		this.rebase(now.snapshot());
	}

	/** Where the document stands: the render, unless an undo or a queued edit is ahead of it. */
	current(
		document: RenderedDocument,
		liveSlides: PptxSlide[] | undefined,
		editNonce: number,
	): RenderedDocument {
		const baseline = this.#isStale(document) ? this.#baseline : null;
		const slides = liveSlides ?? baseline?.slides ?? document.slides;
		if (!baseline && slides === document.slides) {
			return { ...document, editNonce };
		}
		return {
			...document,
			slides,
			activeSlideIndex: baseline?.activeSlideIndex ?? document.activeSlideIndex,
			editNonce,
			snapshot: () => ({
				...(baseline ? cloneHistorySnapshot(baseline) : document.snapshot()),
				slides: slides.map(cloneSlide),
			}),
		};
	}

	/** The baseline is now `snapshot`, which the render with `editNonce` will show. */
	adopt(snapshot: EditorHistorySnapshot, editNonce: number): void {
		this.#baseline = cloneHistorySnapshot(snapshot);
		this.#serialized = serializeHistoryDocument(snapshot);
		this.#ahead = { nonce: editNonce, shown: true };
	}

	/**
	 * Take `map` over the baseline without a step: slides of a deck that opened early arrived, and
	 * the render with `editNonce` shows them. That render is still examined, for it may carry an
	 * edit too. Call `settle` first, so an edit made before the arrival stays a step of its own.
	 */
	absorb(map: (snapshot: EditorHistorySnapshot) => EditorHistorySnapshot, editNonce: number): void {
		if (this.#baseline) {
			this.rebase(map(this.#baseline));
		}
		this.#ahead = { nonce: editNonce, shown: false };
		this.#gate = '';
		this.#examined = null;
	}

	/** Record the explicit step from `before` to `after`, and first any change still pending. */
	commit(
		before: EditorHistorySnapshot,
		after: EditorHistorySnapshot,
		label: string | undefined,
		editNonce: number,
	): void {
		recordExplicitSlideUpdate(this.#history, this.#baseline, before, label);
		this.adopt(after, editNonce);
		// Other edits may be queued for the same render, so that one is still examined.
		this.#ahead = { nonce: editNonce, shown: false };
	}

	/** Take `snapshot` as the baseline without a step: the deck was loaded or saved. */
	rebase(snapshot: EditorHistorySnapshot | null): void {
		this.#baseline = snapshot;
		this.#serialized = snapshot ? serializeHistoryDocument(snapshot) : '';
	}

	/** Start over for another document. */
	reset(snapshot: EditorHistorySnapshot | null): void {
		this.rebase(snapshot);
		this.#examined = null;
		this.#ahead = null;
	}

	/** A deck without a Notes or Handout Master gets one when its view opens: that is no edit. */
	#adoptNewMasters(masters: HistoryAuxiliaryMasters): void {
		if (this.#baseline) {
			const { notesMaster, handoutMaster } = this.#baseline.auxiliaryMasters ?? {};
			this.#baseline = {
				...this.#baseline,
				auxiliaryMasters: {
					notesMaster: notesMaster ?? masters.notesMaster,
					handoutMaster: handoutMaster ?? masters.handoutMaster,
				},
			};
		}
	}

	#mastersEdited({ auxiliaryMasters, slideMasters }: RenderedDocument): boolean {
		const baseline = this.#baseline;
		if (!baseline) {
			return false;
		}
		const known = baseline.auxiliaryMasters;
		if (known && !sameMasters(known, auxiliaryMasters)) {
			return true;
		}
		if (slideMastersEdited(baseline.slideMasters, slideMasters)) {
			return true;
		}
		if (slideMasters && baseline.slideMasters !== slideMasters) {
			// Reloaded by a command of the view, or on another theme part: not compared again.
			this.#baseline = { ...baseline, slideMasters };
		}
		return false;
	}

	/** Keep the baseline's index current, so an undo returns to the slide that was edited. */
	#moveTo(activeSlideIndex: number): void {
		if (this.#baseline && this.#baseline.activeSlideIndex !== activeSlideIndex) {
			this.#baseline = { ...this.#baseline, activeSlideIndex };
		}
	}
}

/**
 * Skips the deep comparison when no edit was announced and the slide and element counts match.
 *
 * The counters are part of it because the counts alone cannot see a content-only edit, and a
 * content-only edit (an inspector field, a ribbon format command, an inline-text commit) is still
 * an undo step. Opening the gate only costs a stringify: the comparison behind it rejects a commit
 * that changed nothing. Edits made inside `withoutUndoStep` announce nothing and stay behind it.
 */
function gateOf(document: RenderedDocument): string {
	const { slides, activeSlideIndex, canvasSize, editNonce, pointerKey } = document;
	return `${pointerKey}|${editNonce}|${slides.length}|${activeSlideIndex}|${canvasSize.width}x${canvasSize.height}|${slides
		.map((slide) => `${slide.id}:${slide.elements.length}`)
		.join('/')}`;
}

function sameDocumentObjects(a: RenderedDocument, b: RenderedDocument): boolean {
	return (
		a.slides === b.slides &&
		a.templates === b.templates &&
		a.theme === b.theme &&
		a.slideMasters === b.slideMasters &&
		sameMasters(a.auxiliaryMasters, b.auxiliaryMasters)
	);
}

function sameMasters(
	a: HistoryAuxiliaryMasters | undefined,
	b: HistoryAuxiliaryMasters | undefined,
): boolean {
	return a?.notesMaster === b?.notesMaster && a?.handoutMaster === b?.handoutMaster;
}
