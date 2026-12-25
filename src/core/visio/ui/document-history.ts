import type { DrawingLink, joinLinks } from '../collab/drawing-link';

/** Source snapshots only. No document model is serialized by the viewer. */
export interface EditDiagnostic {
	readonly code: string;
	readonly message: string;
}
export interface VsdxExportResult {
	bytes: Uint8Array;
	dirty: boolean;
	/** Persist this export separately and keep the original document and recovery state. */
	keepOriginal?: boolean;
	diagnostics: readonly EditDiagnostic[];
}
export interface ViewerEditState {
	readonly sourceAvailable: boolean;
	readonly busy: boolean;
	readonly dirty: boolean;
	readonly canUndo: boolean;
	readonly canRedo: boolean;
	readonly historyTruncated: boolean;
	readonly error: Error | null;
	readonly diagnostics: readonly EditDiagnostic[];
}
export const EMPTY_EDIT_STATE: ViewerEditState = Object.freeze({
	sourceAvailable: false,
	busy: false,
	dirty: false,
	canUndo: false,
	canRedo: false,
	historyTruncated: false,
	error: null,
	diagnostics: Object.freeze([]),
});
export const EDIT_HISTORY_LIMITS = Object.freeze({ maxBytes: 96 * 1024 * 1024, maxEntries: 20 });
/** A requested undo depth as a snapshot count: whole, at least 2 (one undo), at most the cap. */
export const clampHistoryEntries = (entries: number): number =>
	Math.min(
		EDIT_HISTORY_LIMITS.maxEntries,
		Math.max(2, Number.isFinite(entries) ? Math.round(entries) : EDIT_HISTORY_LIMITS.maxEntries),
	);
export interface SourceSnapshot {
	readonly bytes: Uint8Array;
	readonly diagnostics: readonly EditDiagnostic[];
}
/** One undoable step. The object stays the same while its snapshots are made anew. */
export interface HistoryStep {
	readonly before: SourceSnapshot;
	readonly after: SourceSnapshot;
}
type Step = { -readonly [K in keyof HistoryStep]: HistoryStep[K] };

/** What undo or redo has to do. */
export interface HistoryMove {
	readonly kind: 'undo' | 'redo';
	readonly step: HistoryStep;
	/** The snapshot to show, unless others changed the drawing since the step was made. */
	readonly target: SourceSnapshot;
	/**
	 * Others changed the drawing: the step's own changes, `from` to `to`, have to be made again in
	 * `current`. `link` says where what `from` has is there.
	 */
	readonly replay?: {
		readonly from: Uint8Array;
		readonly to: Uint8Array;
		readonly current: Uint8Array;
		readonly link: DrawingLink | undefined;
	};
}
export interface ReplayedMove {
	readonly bytes: Uint8Array;
	/** Where what `replay.to` has is in `bytes`. */
	readonly link: DrawingLink | undefined;
}

const NEVER_SAVED: SourceSnapshot = Object.freeze({
	bytes: new Uint8Array(),
	diagnostics: Object.freeze([]),
});

/**
 * Private controller-owned bytes; transient worker copies and models are separate from this budget.
 * Every step keeps the drawing before and after it. When a version with the changes of others is
 * received, the steps stay as they are, and links remember what their pages and shapes are called
 * in the drawing that is shown now; undo then makes the step's changes, reversed, in that drawing.
 */
export class DocumentHistory {
	/** The last saved snapshot: the first one until the host calls `markClean()`. */
	#baseline: SourceSnapshot;
	#current: SourceSnapshot;
	#steps: Step[] = [];
	/** How many of the steps are done; the others can be done again. */
	#index = 0;
	/**
	 * Between two steps, from the one that was left last to the other. `#joints[n]` lies below step
	 * `n`: up to `#index` from `after` of the step below to `before`, above it the other way round.
	 */
	#joints: (DrawingLink | undefined)[] = [];
	/** From `after` of the next step to undo, and from `before` of the next to redo, to now. */
	#undoLink: DrawingLink | undefined;
	#redoLink: DrawingLink | undefined;
	/** Comes with the first received version: without one there are no links. */
	#join: typeof joinLinks | undefined;
	#truncated = false;
	#maxEntries: number = EDIT_HISTORY_LIMITS.maxEntries;
	readonly #maxBytes: number;
	/**
	 * `maxBytes` caps the bytes retained by every snapshot together (the pinned original included);
	 * it defaults to `EDIT_HISTORY_LIMITS.maxBytes` and is injectable so tests need not allocate it.
	 */
	constructor(
		bytes: Uint8Array,
		maxEntries?: number,
		maxBytes: number = EDIT_HISTORY_LIMITS.maxBytes,
	) {
		if (maxEntries !== undefined) this.#maxEntries = clampHistoryEntries(maxEntries);
		this.#maxBytes = maxBytes;
		this.#baseline = { bytes: bytes.slice(), diagnostics: Object.freeze([]) };
		this.#current = this.#baseline;
	}
	get original(): SourceSnapshot {
		return this.#baseline;
	}
	/** Declare the current snapshot saved: it becomes the reference `dirty` is measured against. */
	markClean(): void {
		this.#baseline = this.current;
	}
	/** The VBA session belongs to the recovered package. Keep its original pinned for
	 * dirty tracking, but do not restore a different project through drawing undo. */
	startRecoveryHistory(): void {
		this.#steps = [];
		this.#joints = [];
		this.#index = 0;
		this.#undoLink = this.#redoLink = undefined;
		this.#truncated = false;
	}
	get current(): SourceSnapshot {
		return this.#current;
	}
	get undoTarget(): SourceSnapshot | undefined {
		return this.#steps[this.#index - 1]?.before;
	}
	get redoTarget(): SourceSnapshot | undefined {
		return this.#steps[this.#index]?.after;
	}
	get state(): ViewerEditState {
		return Object.freeze({
			...EMPTY_EDIT_STATE,
			sourceAvailable: true,
			dirty: this.current !== this.original,
			canUndo: !!this.undoTarget,
			canRedo: !!this.redoTarget,
			historyTruncated: this.#truncated,
			diagnostics: this.current.diagnostics,
		});
	}
	/** Adds an edit as a step and returns it. */
	append(bytes: Uint8Array, diagnostics: readonly EditDiagnostic[]): HistoryStep {
		const after = {
			bytes: bytes.slice(),
			diagnostics: Object.freeze(
				diagnostics.map((note) => Object.freeze({ code: note.code, message: note.message })),
			),
		};
		const step = { before: this.#current, after };
		this.#steps = [...this.#steps.slice(0, this.#index), step];
		this.#joints = [...this.#joints.slice(0, this.#index), this.#undoLink];
		this.#index++;
		this.#current = after;
		this.#undoLink = this.#redoLink = undefined;
		this.#trim();
		return step;
	}
	/**
	 * Shows a version with the changes of others, which is no step: undo does not take it back.
	 * `link` says where what the current snapshot has is in it, and `join` puts links together (only
	 * live changes load it). Without `isUnsaved` it is what is stored.
	 */
	receive(
		bytes: Uint8Array,
		link: DrawingLink | undefined,
		isUnsaved: boolean,
		join: typeof joinLinks,
	): void {
		this.#join = join;
		this.#current = { bytes: bytes.slice(), diagnostics: this.#current.diagnostics };
		this.#baseline = isUnsaved ? NEVER_SAVED : this.#current;
		this.#undoLink = join(this.#undoLink, link);
		this.#redoLink = join(this.#redoLink, link);
		while (this.#steps.length && this.#retainedBytes() > this.#maxBytes)
			if (this.#index > 0) this.#dropFirst();
			else this.#dropLast();
	}
	/** Shows another version of the drawing and starts the history anew with it. */
	restart(bytes: Uint8Array, isUnsaved: boolean): void {
		this.startRecoveryHistory();
		this.#current = { bytes: bytes.slice(), diagnostics: Object.freeze([]) };
		this.#baseline = isUnsaved ? NEVER_SAVED : this.#current;
	}
	/** Keep at most `entries` snapshots (the original plus its edits), dropping the oldest first. */
	set maxEntries(entries: number) {
		this.#maxEntries = clampHistoryEntries(entries);
		// Lowering the depth while undone drops redo steps from the far end before any undo step.
		while (this.#steps.length + 1 > this.#maxEntries)
			if (this.#index > 0) this.#dropFirst();
			else this.#dropLast();
	}
	get maxEntries(): number {
		return this.#maxEntries;
	}
	#dropFirst(): void {
		this.#steps.shift();
		this.#joints.shift();
		this.#index--;
		this.#truncated = true;
		// Nothing lies below the first step.
		if (this.#index === 0) this.#undoLink = undefined;
	}
	#dropLast(): void {
		this.#steps.pop();
		this.#joints.pop();
		if (this.#index === this.#steps.length) this.#redoLink = undefined;
	}
	#retainedBytes(): number {
		let sum = 0;
		const steps = this.#steps.flatMap(({ before, after }) => [before, after]);
		for (const entry of new Set([this.original, this.#current, ...steps]))
			sum += entry.bytes.byteLength;
		return sum;
	}
	#trim(): void {
		while (this.#steps.length + 1 > this.#maxEntries || this.#retainedBytes() > this.#maxBytes) {
			// Original remains privately pinned even when no longer reachable through undo.
			if (this.#index === 0) throw new Error('Source snapshots exceed the retained history limit.');
			this.#dropFirst();
		}
	}
	/** What the next undo or redo has to do; undefined when there is nothing to undo or redo. */
	plan(kind: 'undo' | 'redo'): HistoryMove | undefined {
		const isUndo = kind === 'undo';
		const step = this.#steps[isUndo ? this.#index - 1 : this.#index];
		if (!step) return undefined;
		const [from, target] = isUndo ? [step.after, step.before] : [step.before, step.after];
		if (from === this.#current) return { kind, step, target };
		const link = isUndo ? this.#undoLink : this.#redoLink;
		const replay = { from: from.bytes, to: target.bytes, current: this.#current.bytes, link };
		return { kind, step, target, replay };
	}
	/** Undo or redo was done: as planned, or `replayed` in what others had changed. */
	accept(move: HistoryMove, replayed?: ReplayedMove): void {
		const now = this.plan(move.kind);
		if (
			!now ||
			now.step !== move.step ||
			now.target !== move.target ||
			now.replay?.current !== move.replay?.current ||
			!now.replay !== !replayed
		)
			throw new Error('The history target is stale.');
		const step = move.step as Step;
		const here = this.#current;
		const next = replayed
			? { bytes: replayed.bytes.slice(), diagnostics: move.target.diagnostics }
			: move.target;
		// The step now leads from what is shown to what was shown, so taking it back is exact.
		if (move.kind === 'undo') {
			if (this.#index < this.#steps.length) this.#joints[this.#index] = this.#redoLink;
			step.after = here;
			step.before = next;
			this.#index--;
			this.#redoLink = undefined;
			this.#undoLink = this.#index > 0 ? this.#passed(this.#index, replayed) : undefined;
		} else {
			this.#joints[this.#index] = this.#undoLink;
			step.before = here;
			step.after = next;
			this.#index++;
			this.#undoLink = undefined;
			this.#redoLink =
				this.#index < this.#steps.length ? this.#passed(this.#index, replayed) : undefined;
		}
		this.#current = next;
	}
	#passed(joint: number, replayed: ReplayedMove | undefined): DrawingLink | undefined {
		return this.#join?.(this.#joints[joint], replayed?.link);
	}
	move(target: SourceSnapshot): void {
		const move = [this.plan('undo'), this.plan('redo')].find(
			(plan) => plan?.target === target && !plan.replay,
		);
		if (!move) throw new Error('The history target is stale.');
		this.accept(move);
	}
	export(): VsdxExportResult {
		return {
			bytes: this.current.bytes.slice(),
			dirty: this.current !== this.original,
			diagnostics: this.current.diagnostics,
		};
	}
}
