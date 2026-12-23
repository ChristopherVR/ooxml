/** Queuing the methods of the object model: ones that change, ones that return a value or an object. */
import { PowerPointApiError, invalid, notFound } from '../errors';
import { ClientResult } from './client-result';
import type { ClientObject } from './client-object';
import type { DeckTransaction } from './deck-transaction';
import { callText, createItem, hasState, modelOf, snapshot, stateOf } from './object-state';
import type { TextKind } from './request-queue';
import type { Awaitable, ClientObjectClass, CollectionMembers } from './object-types';

/** The arguments of a method: plain data copied, objects of this context kept, also in a list. */
function takeArguments(object: object, label: string, args: readonly unknown[], kind?: TextKind) {
	const state = stateOf(object);
	const take = (value: unknown): unknown => {
		if (value && typeof value === 'object' && hasState(value)) {
			if (stateOf(value).context !== state.context)
				throw PowerPointApiError.at(label, invalid('The object belongs to another context'));
			return value;
		}
		return snapshot(state, label, value, kind);
	};
	return args.map((value) =>
		Array.isArray(value) && value.some((item) => item && typeof item === 'object' && hasState(item))
			? value.map(take)
			: take(value),
	);
}

interface CallOptions {
	/** Does nothing, instead of failing, when the object is gone. */
	optional?: boolean;
	/** The call does not change the deck model: it reads, or it edits attached data or the file. */
	keepsDeck?: boolean;
	/** A string argument is a Base64 file, which has a limit of its own. */
	takesFile?: boolean;
}

/** Queues a method that changes something. */
export function queueCall<M>(
	object: ClientObject,
	name: string,
	args: readonly unknown[],
	run: (model: M, args: unknown[], transaction: DeckTransaction) => Awaitable<void>,
	options: CallOptions = {},
): void {
	const state = stateOf(object);
	const label = callText(object, name, args);
	const values = takeArguments(object, label, args, options.takesFile ? 'package' : 'text');
	state.context.queue.add({
		label,
		run: async (transaction) => {
			const model = options.optional
				? await state.locate(transaction)
				: await modelOf(state, transaction);
			if (model === null || model === undefined) return;
			if (!options.keepsDeck) await transaction.edit();
			await run(model as M, values, transaction);
		},
	});
}

/** Queues a method that returns a plain value. */
export function queueResult<M, T>(
	object: ClientObject,
	name: string,
	args: readonly unknown[],
	run: (model: M, args: unknown[], transaction: DeckTransaction) => Awaitable<T>,
): ClientResult<T> {
	return new ClientResult<T>(callText(object, name, args), (settle) => {
		queueCall<M>(
			object,
			name,
			args,
			async (model, values, transaction) => {
				const value = await run(model, values, transaction);
				transaction.deliver(() => settle(value));
			},
			{ keepsDeck: true },
		);
	});
}

interface ItemLookup<M, K> {
	/** Runs once, when the call is reached: the key the item keeps, or null when there is none. */
	pick(model: M, args: unknown[], transaction: DeckTransaction): Awaitable<K | null>;
	/** Finds the item again for later calls. */
	find(model: M, key: K, transaction: DeckTransaction): unknown;
	/** An item that is not there makes a null object instead of an error. */
	orNull?: boolean;
	missing?: () => PowerPointApiError;
}

/** Queues a method that returns an object. */
export function queueItem<M, K, T extends ClientObject>(
	object: ClientObject,
	type: ClientObjectClass<T>,
	name: string,
	args: readonly unknown[],
	lookup: ItemLookup<M, K>,
): T {
	const parent = stateOf(object);
	const label = callText(object, name, args);
	const values = takeArguments(object, label, args);
	let picked: { key: K | null } | undefined;
	const item = createItem(parent, type, label, (model, transaction) => {
		if (!picked)
			throw new PowerPointApiError(
				'InvalidOperation',
				'The object comes from a batch that failed: get it again',
			);
		return picked.key === null ? null : lookup.find(model as M, picked.key, transaction);
	}) as T;
	const state = stateOf(item);
	parent.context.queue.add({
		label,
		run: async (transaction) => {
			const model = lookup.orNull
				? await parent.locate(transaction)
				: await modelOf(parent, transaction);
			const key =
				model === null || model === undefined
					? null
					: await lookup.pick(model as M, values, transaction);
			if (key === null && !lookup.orNull)
				throw lookup.missing?.() ?? notFound('There is no such item');
			transaction.onFailure(() => {
				picked = undefined;
			});
			picked = { key };
			transaction.deliver(() => {
				state.isNull = key === null;
			});
		},
	});
	return item;
}

/** How the items of a collection are found. */
export function collectionOf<M>(object: ClientObject): CollectionMembers<M> {
	const { collection } = stateOf(object).members;
	if (!collection) throw invalid('The object is not a collection');
	return collection as unknown as CollectionMembers<M>;
}

/** The model of an object passed as an argument. */
export async function argumentModel<M>(
	value: unknown,
	type: ClientObjectClass,
	transaction: DeckTransaction,
): Promise<M> {
	if (!(value instanceof type)) throw invalid('Expected an object of another type');
	return (await modelOf(stateOf(value), transaction)) as M;
}
