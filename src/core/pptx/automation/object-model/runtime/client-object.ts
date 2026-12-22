/**
 * The objects a script holds. Each stands for something in the deck that a queued call finds when
 * `context.sync()` runs it; properties read what a `load` brought back. A class only describes
 * its members (`ObjectMembers`) and its methods; everything else lives here.
 */
import { PowerPointApiError, invalid, unsupported } from '../errors';
import type { RequestContext } from '../request-context';
import { loadInto, checkTree } from './load-objects';
import { loadTree, type LoadTree } from './load-paths';
import {
	argumentText,
	blankState,
	hasState,
	modelOf,
	navigate,
	setState,
	shorten,
	snapshot,
	stateOf,
} from './object-state';
import type { ClientContext, ClientObjectClass, ObjectState, PropertyMember } from './object-types';

function readProperty(state: ObjectState, name: string): unknown {
	if (!state.loaded.has(name))
		throw new PowerPointApiError(
			'PropertyNotLoaded',
			'The property is not available: load it and call context.sync() first',
			`${state.label}.${name}`,
		);
	return state.loaded.get(name);
}

function readItems(state: ObjectState): readonly ClientObject[] {
	if (!state.items)
		throw new PowerPointApiError(
			'PropertyNotLoaded',
			'The items are not available: load them and call context.sync() first',
			`${state.label}.items`,
		);
	return [...state.items];
}

function queueSet(state: ObjectState, name: string, value: unknown, label: string): void {
	const member = state.members.properties[name] as PropertyMember<unknown>;
	const { set } = member;
	if (!set) throw new PowerPointApiError('InvalidArgument', 'The property is read-only', label);
	const copy = snapshot(state, label, value);
	state.context.queue.add({
		label,
		run: async (transaction) => {
			transaction.onFailure(() => state.loaded.delete(name));
			const model = await modelOf(state, transaction);
			await transaction.edit();
			await set.call(member, model, copy, transaction);
			transaction.deliver(() => state.loaded.set(name, copy));
		},
	});
}

const handler: ProxyHandler<ClientObject> = {
	get(target, name) {
		if (typeof name === 'symbol') return Reflect.get(target, name);
		// An object is not a promise: `await shape` hands it back.
		if (name === 'then') return undefined;
		const state = stateOf(target);
		if (Object.hasOwn(state.members.properties, name)) return readProperty(state, name);
		if (state.members.navigation && Object.hasOwn(state.members.navigation, name))
			return navigate(state, name);
		if (name === 'items' && state.members.collection) return readItems(state);
		if (name in target) return Reflect.get(target, name, target);
		throw unsupported(`${state.label}.${name} is not supported by this object model`);
	},
	set(target, name, value) {
		const state = stateOf(target);
		const label = shorten(`${state.label}.${String(name)}`);
		const member =
			typeof name === 'string' && Object.hasOwn(state.members.properties, name)
				? state.members.properties[name]
				: undefined;
		if (typeof name !== 'string' || !member) {
			const known = typeof name === 'string' && (name in target || name === 'items');
			throw new PowerPointApiError(
				known ? 'InvalidArgument' : 'NotSupported',
				known ? 'The member cannot be set' : 'This object model does not support the member',
				label,
			);
		}
		queueSet(state, name, value, label);
		return true;
	},
	defineProperty: () => false,
	deleteProperty: () => false,
	setPrototypeOf: () => false,
};

export abstract class ClientObject {
	constructor(state: ObjectState) {
		const proxy = new Proxy(this, handler);
		setState(this, state);
		setState(proxy, state);
		return proxy;
	}

	/** The request context the object belongs to. */
	get context(): RequestContext {
		return stateOf(this).context.facade();
	}

	/** Whether an `...OrNullObject` call found nothing. Known after `context.sync()`. */
	get isNullObject(): boolean {
		const { isNull, label } = stateOf(this);
		if (isNull === undefined)
			throw new PowerPointApiError(
				'PropertyNotLoaded',
				'The value is available after context.sync()',
				`${label}.isNullObject`,
			);
		return isNull;
	}

	/** Queues reading properties: `"a, b/c"`, an array of such paths, or `{ a: true }`. */
	load(properties?: unknown): this {
		const state = stateOf(this);
		const label = shorten(`${state.label}.load(${argumentText(properties)})`);
		let tree: LoadTree;
		try {
			tree = loadTree(snapshot(state, label, properties));
			checkTree(state.members, tree, state.label);
		} catch (error) {
			throw PowerPointApiError.at(label, error);
		}
		state.context.queue.add({
			label,
			run: async (transaction) =>
				loadInto(state, (await state.locate(transaction)) ?? null, tree, transaction),
		});
		return this;
	}

	/** Sets several properties, those of objects behind a property included. */
	set(properties: Record<string, unknown>): void {
		const state = stateOf(this);
		if (!properties || typeof properties !== 'object' || hasState(properties))
			throw PowerPointApiError.at(`${state.label}.set()`, invalid('Expected plain properties'));
		for (const [name, value] of Object.entries(properties)) {
			if (state.members.navigation && Object.hasOwn(state.members.navigation, name))
				navigate(state, name).set(value as Record<string, unknown>);
			else handler.set?.(this, name, value, this);
		}
	}

	/** The loaded values as plain data. */
	toJSON(): Record<string, unknown> {
		const state = stateOf(this);
		const json: Record<string, unknown> = Object.fromEntries(state.loaded);
		for (const [name, child] of state.children) {
			const value = child.toJSON();
			if (Object.keys(value).length > 0) json[name] = value;
		}
		if (state.items) json['items'] = state.items.map((item) => item.toJSON());
		return json;
	}
}

/** The object scripts start from. */
export function rootObject<T extends ClientObject>(
	context: ClientContext,
	type: ClientObjectClass<T>,
	label: string,
): T {
	return new type({
		...blankState(context, type, label),
		locate: async (transaction) => transaction,
	});
}
