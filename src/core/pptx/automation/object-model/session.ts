/** A presentation scripts edit: the file, its undo history, and `run`. */
import { PowerPointApiError } from './errors';
import { DEFAULT_OBJECT_MODEL_LIMITS, type ObjectModelLimits } from './limits';
import { createRequestContext, type RequestContext } from './request-context';
import { DeckTransaction } from './runtime/deck-transaction';
import type { QueuedCall } from './runtime/request-queue';

interface Snapshot {
	bytes: Uint8Array;
	aliases: ReadonlyMap<string, string>;
}

export interface PresentationSessionOptions {
	/** Limits to change, for scripts the host trusts more or less. */
	limits?: Partial<ObjectModelLimits>;
}

export class PresentationSession {
	readonly limits: ObjectModelLimits;
	#current: Snapshot;
	#undo: Snapshot[] = [];
	#redo: Snapshot[] = [];
	#busy: Promise<unknown> = Promise.resolve();

	constructor(bytes: Uint8Array, options: PresentationSessionOptions = {}) {
		this.limits = { ...DEFAULT_OBJECT_MODEL_LIMITS, ...options.limits };
		this.#current = { bytes: new Uint8Array(bytes), aliases: new Map() };
	}

	/** The presentation as it is now. */
	get bytes(): Uint8Array {
		return this.#current.bytes;
	}

	get canUndo(): boolean {
		return this.#undo.length > 0;
	}

	get canRedo(): boolean {
		return this.#redo.length > 0;
	}

	/** Takes back the last batch that changed something. False when there is none. */
	undo(): boolean {
		return this.#step(this.#undo, this.#redo);
	}

	redo(): boolean {
		return this.#step(this.#redo, this.#undo);
	}

	/** Runs a script function, then whatever it left queued. */
	async run<T>(batch: (context: RequestContext) => T | Promise<T>): Promise<T> {
		const context = createRequestContext(this.limits, (calls) => this.#apply(calls));
		const result = await batch(context);
		await context.sync();
		return result;
	}

	#step(from: Snapshot[], to: Snapshot[]): boolean {
		const next = from.pop();
		if (!next) return false;
		to.push(this.#current);
		this.#current = next;
		return true;
	}

	/** One batch after the other, also for contexts that run at the same time. */
	#apply(calls: readonly QueuedCall[]): Promise<void> {
		const applied = this.#busy.then(() => this.#runBatch(calls));
		this.#busy = applied.catch(() => undefined);
		return applied;
	}

	async #runBatch(calls: readonly QueuedCall[]): Promise<void> {
		const start = this.#current;
		const transaction = new DeckTransaction(start.bytes, start.aliases, this.limits);
		let bytes: Uint8Array | undefined;
		let label = 'context.sync()';
		try {
			for (const call of calls) {
				label = call.label;
				await call.run(transaction);
			}
			label = 'context.sync()';
			bytes = await transaction.finish();
			if (this.#current !== start)
				throw new PowerPointApiError(
					'InvalidOperation',
					'The presentation was undone or redone while the batch ran',
				);
		} catch (error) {
			transaction.fail();
			throw PowerPointApiError.at(label, error);
		}
		if (bytes) {
			this.#undo.push(start);
			if (this.#undo.length > this.limits.undoSteps) this.#undo.shift();
			this.#redo = [];
		}
		// Reading can give a new slide its lasting id too, so the aliases are kept either way.
		this.#current = { bytes: bytes ?? start.bytes, aliases: transaction.aliases };
		transaction.succeed();
	}
}

/** Runs a script function on a file. `bytes` is the new file, or undefined when nothing changed. */
export async function runPowerPoint<T>(
	bytes: Uint8Array,
	batch: (context: RequestContext) => T | Promise<T>,
	options?: PresentationSessionOptions,
): Promise<{ result: T; bytes: Uint8Array | undefined }> {
	const session = new PresentationSession(bytes, options);
	const before = session.bytes;
	const result = await session.run(batch);
	return { result, bytes: session.bytes === before ? undefined : session.bytes };
}
