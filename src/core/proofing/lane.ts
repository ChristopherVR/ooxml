// Asking one service: one small batch at a time, and less and less often while it fails.

/** Between two batches, so that a long document does not flood the service. */
const GAP_MS = 150;
/** A service that says nothing for this long has failed. */
const TIMEOUT_MS = 30_000;
const RETRY_MS = 5_000;
const RETRY_LIMIT_MS = 5 * 60_000;
/** Text that changes without a pause, as co-authors write it, is looked at this often. */
const PATIENCE_MS = 5_000;

export interface LaneWork<T> {
	/** The next batch in the order of the document, or nothing once every text has an answer. */
	next(): T | undefined;
	ask(batch: T, signal: AbortSignal): Promise<unknown>;
	/** Keeps the answer. */
	answered(batch: T, answer: unknown): void;
	/** Goes back to the start of the document: the failed batch is asked again. */
	restart(): void;
}

export class Lane<T> {
	#timer: ReturnType<typeof setTimeout> | undefined;
	#request: AbortController | undefined;
	#failures = 0;
	/** Nothing is asked before this: the user is typing, or the service has just failed. */
	#notBefore = 0;
	/** When the first change came that nothing has looked at yet. */
	#since: number | undefined;

	constructor(private readonly work: LaneWork<T>) {}

	/** The document changed: starts from the top again once `delay` ms pass without a change. */
	update(delay: number): void {
		this.work.restart();
		this.#since ??= Date.now();
		this.#schedule(Math.max(0, Math.min(delay, this.#since + PATIENCE_MS - Date.now())));
	}

	/** Looks for work once nothing has asked to wait for `delay` ms. */
	#schedule(delay: number): void {
		this.#notBefore = Math.max(this.#notBefore, Date.now() + delay);
		// The request that is out looks again itself.
		if (this.#request) return;
		clearTimeout(this.#timer);
		this.#timer = setTimeout(() => void this.#run(), this.#notBefore - Date.now());
	}

	/** Ends the request that is out and asks nothing more until the next `update`. */
	stop(): void {
		this.#since = undefined;
		clearTimeout(this.#timer);
		this.#request?.abort();
		this.#request = undefined;
	}

	async #run(): Promise<void> {
		this.#since = undefined;
		const batch = this.work.next();
		if (batch === undefined) return;
		const request = (this.#request = new AbortController());
		let timeout: ReturnType<typeof setTimeout> | undefined;
		try {
			const answer = await Promise.race([
				this.work.ask(batch, request.signal),
				new Promise<never>((_resolve, reject) => {
					timeout = setTimeout(() => {
						request.abort();
						reject(new Error('The proofing service did not answer in time.'));
					}, TIMEOUT_MS);
				}),
			]);
			if (this.#request !== request) return;
			this.#failures = 0;
			this.work.answered(batch, answer);
		} catch {
			if (this.#request !== request) return;
			// The document is not disturbed by a service that is down: it only has no new marks.
			const wait = Math.min(RETRY_MS * 2 ** this.#failures, RETRY_LIMIT_MS);
			this.#notBefore = Math.max(this.#notBefore, Date.now() + wait);
			this.#failures++;
			this.work.restart();
		} finally {
			clearTimeout(timeout);
			// Not once it was stopped, even if another request is out by now.
			if (this.#request === request) {
				this.#request = undefined;
				this.#schedule(GAP_MS);
			}
		}
	}
}
