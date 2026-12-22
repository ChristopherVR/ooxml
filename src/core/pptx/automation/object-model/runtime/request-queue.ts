import { PowerPointApiError } from '../errors';
import type { ObjectModelLimits } from '../limits';
import type { DeckTransaction } from './deck-transaction';

export interface QueuedCall {
	/** The call as the script wrote it, for error messages. */
	label: string;
	run(transaction: DeckTransaction): Promise<void>;
}

/** A string argument is text, or a presentation as Base64, which has limits of its own. */
export type TextKind = 'text' | 'package';

/** The calls a script has queued since the last sync, within the limits. */
export class RequestQueue {
	#calls: QueuedCall[] = [];
	#characters = { text: 0, package: 0 };
	#refused: PowerPointApiError | undefined;

	constructor(readonly limits: ObjectModelLimits) {}

	add(call: QueuedCall): void {
		if (this.#refused) throw this.#refused;
		if (this.#calls.length >= this.limits.operations)
			throw this.#refuse(call.label, `One batch may queue ${this.limits.operations} calls`);
		this.#calls.push(call);
	}

	/** Counts a string argument of `call`. */
	countText(call: string, value: string, kind: TextKind = 'text'): void {
		const [one, all] =
			kind === 'text'
				? [this.limits.textLength, this.limits.batchTextLength]
				: [this.limits.packageLength, this.limits.batchPackageLength];
		if (value.length > one)
			throw this.#refuse(call, `The ${kind} is longer than ${one} characters`);
		this.#characters[kind] += value.length;
		if (this.#characters[kind] > all)
			throw this.#refuse(call, `One batch may pass ${all} characters of ${kind}`);
	}

	/** Takes the queued calls. A batch that went over a limit is dropped whole, never cut short. */
	take(): QueuedCall[] {
		const calls = this.#calls;
		const refused = this.#refused;
		this.#calls = [];
		this.#characters = { text: 0, package: 0 };
		this.#refused = undefined;
		if (refused) throw refused;
		return calls;
	}

	#refuse(call: string, message: string): PowerPointApiError {
		this.#refused = new PowerPointApiError('LimitExceeded', message, call);
		return this.#refused;
	}
}
