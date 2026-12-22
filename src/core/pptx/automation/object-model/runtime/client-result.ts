import { PowerPointApiError } from '../errors';

/** The value of a queued call that returns one: readable after `context.sync()`. */
export class ClientResult<T> {
	readonly #name: string;
	#settled: { value: T } | undefined;

	constructor(name: string, onSettle: (settle: (value: T) => void) => void) {
		this.#name = name;
		onSettle((value) => {
			this.#settled = { value };
		});
	}

	get value(): T {
		if (!this.#settled)
			throw new PowerPointApiError(
				'ValueNotLoaded',
				'The value is available after context.sync()',
				this.#name,
			);
		return this.#settled.value;
	}
}
