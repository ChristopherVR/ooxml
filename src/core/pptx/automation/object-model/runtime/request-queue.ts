import { PowerPointApiError } from '../errors';
import type { ObjectModelLimits } from '../limits';
import type { DeckTransaction } from './deck-transaction';

export interface QueuedCall {
	/** The call as the script wrote it, for error messages. */
	label: string;
	run(transaction: DeckTransaction): Promise<void>;
}

/** The calls a script has queued since the last sync, within the limits. */
export class RequestQueue {
	#calls: QueuedCall[] = [];
	#text = 0;
	#refused: PowerPointApiError | undefined;

	constructor(readonly limits: ObjectModelLimits) {}

	add(call: QueuedCall): void {
		if (this.#refused) throw this.#refused;
		if (this.#calls.length >= this.limits.operations)
			throw this.#refuse(call.label, `One batch may queue ${this.limits.operations} calls`);
		this.#calls.push(call);
	}

	/** Counts a string argument of `call`. */
	countText(call: string, value: string, limit = this.limits.textLength): void {
		if (value.length > limit)
			throw this.#refuse(call, `The text is longer than ${limit} characters`);
		if (limit !== this.limits.textLength) return;
		this.#text += value.length;
		if (this.#text > this.limits.batchTextLength)
			throw this.#refuse(call, `One batch may pass ${this.limits.batchTextLength} characters`);
	}

	/** Takes the queued calls. A batch that went over a limit is dropped whole, never cut short. */
	take(): QueuedCall[] {
		const calls = this.#calls;
		const refused = this.#refused;
		this.#calls = [];
		this.#text = 0;
		this.#refused = undefined;
		if (refused) throw refused;
		return calls;
	}

	#refuse(call: string, message: string): PowerPointApiError {
		this.#refused = new PowerPointApiError('LimitExceeded', message, call);
		return this.#refused;
	}
}
