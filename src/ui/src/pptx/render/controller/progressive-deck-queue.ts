/**
 * What waits for the rest of a long deck: saves and exports, and the commands that change the
 * whole deck. Part of `createProgressiveDeckController`, which owns when the list opens and when
 * it is dropped.
 *
 * One list, run strictly in the order asked for. A command ends only when its edit is what the host
 * shows, so the next command and the next save read it. A command edits slides the user may be
 * typing on by then, so it waits for an open text editor to close, and what was asked for after it
 * waits too. Every wait has an end: nothing holds the list for good.
 *
 * @module render/controller/progressive-deck-queue
 */

/** How often a whole deck looks again whether the text a command waits for is still edited. */
const EDIT_POLL_MS = 100;
/** How long a save waits behind a command held back by typing. It then goes ahead without it. */
const SAVE_HOLD_MS = 10_000;
/** How long the list waits for one command to end. */
const TASK_MS = 10_000;
/** How long, and how often, the list looks whether the host shows the last edit. */
const SHOWN_MS = 5_000;
const SHOWN_POLL_MS = 16;

export interface WhenCompleteOptions {
	/** The task changes slides: it also waits until no text on a slide is being edited. */
	edit?: boolean | undefined;
	/** Takes the task off the list; its promise rejects. */
	signal?: AbortSignal | undefined;
}

interface WaitingTask {
	edit: boolean;
	/** When it was asked for, or when the deck became whole if that is later. */
	since: number;
	run(): Promise<unknown>;
	drop(error: Error): void;
}

/** Why a waiting task did not run: the load failed, another deck was opened, or it was taken back. */
export const unfinishedDeck = (): Error => new Error('The presentation did not finish loading.');

const pause = (ms: number): Promise<void> => new Promise((resolve) => setTimeout(resolve, ms));

/** Settles with `work`, or after `ms`; never rejects. */
async function atMost(work: Promise<unknown>, ms: number): Promise<void> {
	let timer: ReturnType<typeof setTimeout> | undefined;
	const limit = new Promise<void>((resolve) => (timer = setTimeout(resolve, ms)));
	await Promise.race([work.catch(() => undefined), limit]);
	clearTimeout(timer);
}

export interface ProgressiveDeckQueueHost {
	/** The list changed on its own. */
	changed(): void;
	/** Whether text on a slide is being edited. */
	editing?: (() => boolean) | undefined;
	/** Whether the host shows, and would save, every edit made so far. Yes without it. */
	shown?: (() => boolean) | undefined;
}

export interface ProgressiveDeckQueue {
	readonly size: number;
	/** Something waits or runs, so what is asked for now takes its place behind it. */
	readonly busy: boolean;
	/** It is the turn of a save: one that asks again before it reads the deck need not wait again. */
	readonly saving: boolean;
	add<T>(task: () => T | Promise<T>, options: WhenCompleteOptions): Promise<T>;
	/** The deck is whole: run the list. */
	start(): void;
	/** Nothing on the list will run. */
	drop(): void;
}

export function createProgressiveDeckQueue(host: ProgressiveDeckQueueHost): ProgressiveDeckQueue {
	const editing = (): boolean => host.editing?.() === true;
	let tasks: WaitingTask[] = [];
	let whole = false;
	let running = false;
	let saving = false;
	let poll: ReturnType<typeof setTimeout> | undefined;

	const whenShown = async (): Promise<void> => {
		const end = Date.now() + SHOWN_MS;
		while (host.shown?.() === false && Date.now() < end) await pause(SHOWN_POLL_MS);
	};
	const takeNext = (): WaitingTask | undefined => {
		let index = 0;
		if (tasks[0]?.edit && editing()) {
			const overdue = Date.now() - SAVE_HOLD_MS;
			index = tasks.findIndex((task) => !task.edit && task.since <= overdue);
		}
		return index < 0 ? undefined : tasks.splice(index, 1)[0];
	};
	const runAll = async (): Promise<void> => {
		if (running || !whole || tasks.length === 0) return;
		running = true;
		clearTimeout(poll);
		poll = undefined;
		await Promise.resolve();
		for (;;) {
			// Text that was just typed has to be in the deck the command reads.
			if (tasks[0]?.edit && !editing()) await whenShown();
			const task = takeNext();
			if (!task) break;
			host.changed();
			const done = task.run();
			if (task.edit) {
				await atMost(done, TASK_MS);
				await whenShown();
			}
			// What waited for this task continues first: a save starts to read the deck.
			saving = !task.edit;
			await pause(0);
			saving = false;
		}
		running = false;
		if (tasks.length > 0) poll = setTimeout(() => void runAll(), EDIT_POLL_MS);
	};
	return {
		get size() {
			return tasks.length;
		},
		get busy() {
			return running || tasks.length > 0;
		},
		get saving() {
			return saving;
		},
		add<T>(task: () => T | Promise<T>, { edit, signal }: WhenCompleteOptions): Promise<T> {
			return new Promise<T>((resolve, reject) => {
				if (signal?.aborted) {
					reject(unfinishedDeck());
					return;
				}
				const waiting: WaitingTask = {
					edit: edit === true,
					since: Date.now(),
					run: () => {
						signal?.removeEventListener('abort', cancel);
						const result = (async () => task())();
						result.then(resolve, reject);
						return result;
					},
					drop: (error) => {
						signal?.removeEventListener('abort', cancel);
						reject(error);
					},
				};
				const cancel = (): void => {
					tasks = tasks.filter((other) => other !== waiting);
					reject(unfinishedDeck());
					host.changed();
				};
				signal?.addEventListener('abort', cancel, { once: true });
				tasks.push(waiting);
				void runAll();
			});
		},
		start() {
			whole = true;
			const now = Date.now();
			for (const task of tasks) task.since = now;
			void runAll();
		},
		drop() {
			clearTimeout(poll);
			poll = undefined;
			const dropped = tasks;
			tasks = [];
			for (const task of dropped) task.drop(unfinishedDeck());
		},
	};
}
