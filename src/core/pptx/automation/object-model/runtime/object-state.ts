/** Finding what an object stands for, its children, and the names calls get in errors. */
import { PowerPointApiError, invalid, notFound } from '../errors';
import type { ClientObject } from './client-object';
import type { DeckTransaction } from './deck-transaction';
import type { TextKind } from './request-queue';
import type {
	ClientContext,
	ClientObjectClass,
	NavigationMember,
	ObjectState,
} from './object-types';

const states = new WeakMap<object, ObjectState>();

export function setState(object: object, state: ObjectState): void {
	states.set(object, state);
}

export const hasState = (object: object): boolean => states.has(object);

export function stateOf(object: object): ObjectState {
	const state = states.get(object);
	if (!state) throw invalid('Expected an object of this object model');
	return state;
}

const MAX_LABEL = 300;
/** Every call finds its object anew from the presentation, so a chain has to end. */
const MAX_DEPTH = 100;
export const shorten = (label: string) =>
	label.length > MAX_LABEL ? `...${label.slice(-MAX_LABEL)}` : label;

export function argumentText(value: unknown): string {
	if (typeof value === 'string')
		return JSON.stringify(value.length > 30 ? `${value.slice(0, 30)}...` : value);
	if (value === null || typeof value === 'number' || typeof value === 'boolean')
		return String(value);
	return value === undefined ? '' : '{...}';
}

export const callText = (object: object, name: string, args: readonly unknown[]) =>
	shorten(`${stateOf(object).label}.${name}(${args.map(argumentText).join(', ')})`);

export function navigate(state: ObjectState, name: string): ClientObject {
	let child = state.children.get(name);
	if (!child) {
		const member = state.members.navigation?.[name] as NavigationMember<unknown>;
		child = new (member.type())({
			...blankState(state.context, member.type(), `${state.label}.${name}`),
			depth: state.depth,
			locate: async (transaction) => {
				const model = await state.locate(transaction);
				return model === null ? null : member.get(model, transaction);
			},
		});
		state.children.set(name, child);
	}
	return child;
}

export function blankState(context: ClientContext, type: ClientObjectClass, label: string) {
	return {
		context,
		members: type.members,
		label: shorten(label),
		depth: 0,
		loaded: new Map<string, unknown>(),
		children: new Map<string, ClientObject>(),
	};
}

/** The model a call works on; a null object has none. */
export async function modelOf(state: ObjectState, transaction: DeckTransaction): Promise<unknown> {
	const model = await state.locate(transaction);
	if (model === null || model === undefined)
		throw notFound('The object does not exist, or no longer');
	return model;
}

/** Plain data only, copied when the call is queued: a script may change its object afterwards. */
export function snapshot(
	state: ObjectState,
	label: string,
	value: unknown,
	kind?: TextKind,
): unknown {
	if (typeof value === 'string') state.context.queue.countText(label, value, kind);
	if (!value || typeof value !== 'object') {
		if (typeof value === 'function' || typeof value === 'symbol')
			throw PowerPointApiError.at(label, invalid('Expected a plain value'));
		return value;
	}
	if (states.has(value)) return value;
	let copy: unknown;
	try {
		const json = JSON.stringify(value);
		state.context.queue.countText(label, json);
		copy = JSON.parse(json);
	} catch (error) {
		throw PowerPointApiError.at(
			label,
			error instanceof PowerPointApiError ? error : invalid('Expected plain data'),
		);
	}
	return copy;
}

export function createItem(
	parent: ObjectState,
	type: ClientObjectClass,
	label: string,
	find: (parentModel: unknown, transaction: DeckTransaction) => unknown,
): ClientObject {
	const depth = parent.depth + 1;
	if (depth > MAX_DEPTH)
		throw new PowerPointApiError(
			'LimitExceeded',
			`Objects may follow from each other ${MAX_DEPTH} deep`,
			shorten(label),
		);
	return new type({
		...blankState(parent.context, type, label),
		depth,
		locate: async (transaction) => {
			const model = await parent.locate(transaction);
			return model === null ? null : ((await find(model, transaction)) ?? null);
		},
	});
}
