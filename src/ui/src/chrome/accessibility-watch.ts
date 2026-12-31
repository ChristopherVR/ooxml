/** What the status bar says while the checker runs in the background. */
export type AccessibilityStatus = 'good' | 'investigate';

export interface AccessibilityCheck {
	/** Changes with every edit and every other file; `undefined` while nothing is open. */
	revision(): unknown;
	/** How many findings need attention (tips do not count). */
	check(): number | Promise<number>;
	show(status: AccessibilityStatus | undefined): void;
}

/** The pause in the work a check waits for, in milliseconds: at least ten times what one takes. */
const MIN_PAUSE = 1000;
const MAX_PAUSE = 30_000;

/** Office's "Keep accessibility checker running while I work": one check per pause after an edit. */
export class AccessibilityWatch {
	#enabled = false;
	#seen: unknown;
	#status: AccessibilityStatus | undefined;
	#timer: ReturnType<typeof setTimeout> | undefined;
	#pause = MIN_PAUSE;
	constructor(private readonly document: AccessibilityCheck) {}

	set enabled(value: boolean) {
		if (value === this.#enabled) return;
		this.#enabled = value;
		if (value) this.touch();
		else this.stop();
	}

	/** Call with every render: only a new revision asks for a check. */
	touch(): void {
		if (!this.#enabled) return;
		const revision = this.document.revision();
		if (revision === this.#seen) return;
		this.#seen = revision;
		clearTimeout(this.#timer);
		if (revision === undefined) return this.#show(undefined);
		this.#timer = setTimeout(() => void this.#run(revision), this.#pause);
	}

	/** Forgets the last result; turning the setting on again checks afresh. */
	stop(): void {
		clearTimeout(this.#timer);
		this.#enabled = false;
		this.#seen = undefined;
		this.#show(undefined);
	}

	async #run(revision: unknown): Promise<void> {
		const started = performance.now();
		let found: number | undefined;
		try {
			found = await this.document.check();
		} catch {
			// The pane reports why a document cannot be checked; the status bar says nothing.
		}
		this.#pause = Math.min(MAX_PAUSE, Math.max(MIN_PAUSE, (performance.now() - started) * 10));
		// Edited or closed while it ran: the next check answers.
		if (!this.#enabled || revision !== this.#seen) return;
		this.#show(found === undefined ? undefined : found ? 'investigate' : 'good');
	}

	#show(status: AccessibilityStatus | undefined): void {
		if (status === this.#status) return;
		this.#status = status;
		this.document.show(status);
	}
}
