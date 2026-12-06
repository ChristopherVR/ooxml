/**
 * A pausable timer: the page's backstop on a run's time. It counts only while nothing waits for
 * the user (a MsgBox or InputBox pauses it), and fires once.
 */
export interface VbaTimers {
	readonly now: () => number;
	readonly setTimeout: (callback: () => void, ms: number) => unknown;
	readonly clearTimeout: (handle: unknown) => void;
}

export const SYSTEM_TIMERS: VbaTimers = {
	now: () => Date.now(),
	setTimeout: (callback, ms) => setTimeout(callback, ms),
	clearTimeout: (handle) => clearTimeout(handle as ReturnType<typeof setTimeout>),
};

export class Deadline {
	#handle: unknown;
	#remaining = 0;
	#since = 0;
	#pauses = 0;
	#armed = false;

	constructor(
		readonly timers: VbaTimers,
		readonly expire: (reason: string) => void,
	) {}

	#reason = '';

	/** Starts (or restarts) the countdown; a pause in progress holds it. */
	start(ms: number, reason: string): void {
		this.clear();
		this.#armed = true;
		this.#remaining = ms;
		this.#reason = reason;
		if (this.#pauses === 0) this.#tick();
	}

	/** A wait for the user begins: the countdown stops until every pause has ended. */
	pause(): void {
		if (this.#pauses++ > 0 || !this.#armed || this.#handle === undefined) return;
		this.timers.clearTimeout(this.#handle);
		this.#handle = undefined;
		this.#remaining = Math.max(0, this.#remaining - (this.timers.now() - this.#since));
	}

	resume(): void {
		if (this.#pauses === 0 || --this.#pauses > 0 || !this.#armed) return;
		this.#tick();
	}

	clear(): void {
		if (this.#handle !== undefined) this.timers.clearTimeout(this.#handle);
		this.#handle = undefined;
		this.#armed = false;
	}

	/** Forgets the pauses too (the Worker was stopped, so no dialog answer will come). */
	reset(): void {
		this.clear();
		this.#pauses = 0;
	}

	#tick(): void {
		this.#since = this.timers.now();
		this.#handle = this.timers.setTimeout(() => {
			this.#handle = undefined;
			this.#armed = false;
			this.expire(this.#reason);
		}, this.#remaining);
	}
}
