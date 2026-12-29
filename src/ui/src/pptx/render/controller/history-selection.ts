/**
 * What is selected after Undo and Redo, as desktop PowerPoint 16 does it (measured through its
 * object model): Undo shows the slide the command ran on and selects what was selected when it
 * ran, whatever was selected since; Redo selects what was selected once the command had run.
 *
 * The history controller keeps both for each step, by the identity of the step's snapshot.
 *
 * @module render/controller/history-selection
 */

/** The slide on screen and what is selected on it. */
export interface HistorySelection {
	readonly slide: number;
	readonly ids: readonly string[];
	/** The selection's primary element, if the viewer keeps one. */
	readonly primary: string | null;
}

interface StepSelection {
	readonly before: HistorySelection;
	/** Absent until the command has run. */
	after?: HistorySelection;
}

export interface HistorySelections<T> {
	/** A step was recorded for a command that ran, or is about to run, with `before` selected. */
	record(snapshot: T, before?: HistorySelection): void;
	/**
	 * A step moved: `restored` comes back and `current` takes its place on the other stack.
	 * Returns what to select.
	 */
	move(direction: 'undo' | 'redo', restored: T, current: T): HistorySelection | undefined;
	/** A snapshot was replaced by a mapped one. */
	carry(from: T, to: T): void;
}

const INPUTS = ['pointerdown', 'keydown'] as const;

/**
 * Runs `task` once the command that runs now is done. A command selects what it made in the same
 * turn, after its step is recorded. A busy page can take a click or a key before a timer that is
 * due, and that may select something else, so the next of them ends the wait too.
 */
function afterCommand(task: () => void): void {
	const page = typeof window === 'undefined' ? undefined : window;
	const end = (): void => {
		clearTimeout(timer);
		for (const type of INPUTS) page?.removeEventListener(type, end, true);
		task();
	};
	const timer = setTimeout(end, 0);
	for (const type of INPUTS) page?.addEventListener(type, end, true);
}

export function createHistorySelections<T>(
	read: (() => HistorySelection) | undefined,
): HistorySelections<T> {
	// Snapshots are objects in every viewer, each one of its own.
	const steps = new WeakMap<object, StepSelection>();
	const key = (snapshot: T) => snapshot as object;
	/** The step whose command may still be running. */
	let open: StepSelection | undefined;
	const close = (step: StepSelection | undefined): void => {
		if (step && step === open && read) {
			step.after = read();
			open = undefined;
		}
	};
	return {
		record(snapshot, before) {
			if (!read) {
				return;
			}
			const step: StepSelection = { before: before ?? read() };
			steps.set(key(snapshot), step);
			open = step;
			afterCommand(() => close(step));
		},
		move(direction, restored, current) {
			close(open);
			const step = steps.get(key(restored));
			if (!step) {
				return undefined;
			}
			steps.set(key(current), step);
			return direction === 'undo' ? step.before : (step.after ?? step.before);
		},
		carry(from, to) {
			const step = steps.get(key(from));
			if (step) {
				steps.set(key(to), step);
			}
		},
	};
}

interface SlideLike {
	readonly id: string;
	readonly elements: readonly ElementLike[];
}

interface ElementLike {
	readonly id: string;
	readonly children?: readonly ElementLike[];
}

/**
 * `selection` as far as the restored deck has it: the slide within the deck, the elements that
 * are on it (its own, inherited ones and group members), and the primary only if it is one of them.
 */
export function restorableSelection(
	selection: HistorySelection,
	slides: readonly SlideLike[],
	templates: Readonly<Record<string, readonly ElementLike[]>> = {},
): HistorySelection {
	const slide = Math.max(0, Math.min(selection.slide, slides.length - 1));
	const shown = slides[slide];
	const found = new Set<string>();
	const add = (elements: readonly ElementLike[] = []): void => {
		for (const element of elements) {
			found.add(element.id);
			add(element.children);
		}
	};
	add(shown?.elements);
	add(shown && templates[shown.id]);
	const ids = selection.ids.filter((id) => found.has(id));
	const primary =
		selection.primary !== null && ids.includes(selection.primary)
			? selection.primary
			: (ids[0] ?? null);
	return { slide, ids, primary };
}
