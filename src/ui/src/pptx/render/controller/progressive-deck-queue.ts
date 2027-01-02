/**
 * What waits for the rest of a long deck: saves and exports, and the commands that change the
 * whole deck. A waiting command edits slides the user may be typing on by the time the deck is
 * whole, so it also waits for an open text editor to close. Part of
 * `createProgressiveDeckController`, which owns when the list opens and when it is dropped.
 *
 * @module render/controller/progressive-deck-queue
 */

/** How often a whole deck looks again whether the text a command waits for is still edited. */
const EDIT_POLL_MS = 100;

export interface WhenCompleteOptions {
	/** The task changes slides: it also waits until no text on a slide is being edited. */
	edit?: boolean | undefined;
	/** Takes the task off the list; its promise rejects. */
	signal?: AbortSignal | undefined;
}

interface WaitingTask {
	edit: boolean;
	run(): void;
	drop(error: Error): void;
}

/** Why a waiting task did not run: the load failed, another deck was opened, or it was taken back. */
export const unfinishedDeck = (): Error => new Error('The presentation did not finish loading.');

export interface ProgressiveDeckQueue {
	readonly size: number;
	/** Whether a task with these options must wait although the deck is whole. */
	holds(options: WhenCompleteOptions): boolean;
	add<T>(task: () => T | Promise<T>, options: WhenCompleteOptions): Promise<T>;
	/** The deck is whole: take what may run off the list and return the function that runs it. */
	release(): () => void;
	/** Nothing on the list will run. */
	drop(): void;
}

/** `changed` is called when the list changes on its own; `editing` says whether text is edited. */
export function createProgressiveDeckQueue(
	changed: () => void,
	editing: () => boolean = () => false,
): ProgressiveDeckQueue {
	let tasks: WaitingTask[] = [];
	let whole = false;
	let poll: ReturnType<typeof setTimeout> | undefined;

	const lookAgain = (): void => {
		if (!whole || poll !== undefined || tasks.length === 0) return;
		poll = setTimeout(() => {
			poll = undefined;
			const run = release();
			changed();
			run();
		}, EDIT_POLL_MS);
	};
	const release = (): (() => void) => {
		whole = true;
		const busy = editing();
		const ready = tasks.filter((task) => !(busy && task.edit));
		tasks = tasks.filter((task) => busy && task.edit);
		lookAgain();
		return () => {
			for (const task of ready) task.run();
		};
	};
	return {
		get size() {
			return tasks.length;
		},
		holds: ({ edit }) => edit === true && editing(),
		add<T>(task: () => T | Promise<T>, { edit, signal }: WhenCompleteOptions): Promise<T> {
			return new Promise<T>((resolve, reject) => {
				if (signal?.aborted) {
					reject(unfinishedDeck());
					return;
				}
				const waiting: WaitingTask = {
					edit: edit === true,
					run: () => {
						signal?.removeEventListener('abort', cancel);
						// Taken back between the end of the load and this turn: it must not run.
						Promise.resolve()
							.then(() => {
								if (signal?.aborted) throw unfinishedDeck();
								return task();
							})
							.then(resolve, reject);
					},
					drop: (error) => {
						signal?.removeEventListener('abort', cancel);
						reject(error);
					},
				};
				const cancel = (): void => {
					tasks = tasks.filter((other) => other !== waiting);
					reject(unfinishedDeck());
					changed();
				};
				signal?.addEventListener('abort', cancel, { once: true });
				tasks.push(waiting);
				lookAgain();
			});
		},
		release,
		drop() {
			clearTimeout(poll);
			poll = undefined;
			const dropped = tasks;
			tasks = [];
			for (const task of dropped) task.drop(unfinishedDeck());
		},
	};
}
