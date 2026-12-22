/** Runs a `load`: reads the named properties and hands them over once the batch succeeded. */
import { invalid, unsupported } from '../errors';
import type { ClientObject } from './client-object';
import type { DeckTransaction } from './deck-transaction';
import type { LoadTree } from './load-paths';
import { createItem, modelOf, navigate, stateOf } from './object-state';
import type { CollectionMembers, ObjectMembers, ObjectState } from './object-types';

/** Refuses names the object does not have before anything is queued. */
export function checkTree(members: ObjectMembers<never>, tree: LoadTree, label: string): void {
	for (const [name, below] of Object.entries(tree)) {
		if (name === '$all') continue;
		if (Object.hasOwn(members.properties, name)) {
			if (Object.keys(below).length > 0) throw invalid(`${label}.${name} has no properties`);
			continue;
		}
		const type =
			members.navigation && Object.hasOwn(members.navigation, name)
				? members.navigation[name]?.type()
				: members.collection?.type();
		if (!type) throw unsupported(`${label}.${name} cannot be loaded by this object model`);
		if (name === 'items' || (members.navigation && Object.hasOwn(members.navigation, name)))
			checkTree(type.members, below, `${label}.${name}`);
		else checkTree(type.members, { [name]: below }, `${label}.items`);
	}
}

export async function loadInto(
	state: ObjectState,
	model: unknown,
	tree: LoadTree,
	transaction: DeckTransaction,
): Promise<void> {
	transaction.deliver(() => {
		state.isNull = model === null;
	});
	if (model === null) return;
	const members = state.members as unknown as ObjectMembers<unknown>;
	const named = Object.keys(tree).filter((name) => name !== '$all');
	const all = named.length === 0 || '$all' in tree;
	// In the order the object lists them, not the script's: reading an id may save the deck.
	const properties = Object.keys(members.properties).filter((name) => all || name in tree);
	for (const name of properties) {
		transaction.countValue();
		const value = await members.properties[name]?.get(model, transaction);
		transaction.deliver(() => state.loaded.set(name, value));
	}
	const below: LoadTree = { ...tree['items'] };
	let wantsItems = members.collection !== undefined && (all || 'items' in tree);
	for (const name of named) {
		if (members.navigation && Object.hasOwn(members.navigation, name)) {
			const child = stateOf(navigate(state, name));
			const next = await child.locate(transaction);
			await loadInto(child, next ?? null, tree[name] ?? {}, transaction);
		} else if (name !== 'items' && !Object.hasOwn(members.properties, name)) {
			wantsItems = true;
			below[name] = tree[name] ?? {};
		}
	}
	if (wantsItems) await loadItems(state, model, below, transaction);
}

async function loadItems(
	state: ObjectState,
	model: unknown,
	tree: LoadTree,
	transaction: DeckTransaction,
): Promise<void> {
	const collection = state.members.collection as unknown as CollectionMembers<unknown>;
	const items: ClientObject[] = [];
	const keys = await collection.keys(model, transaction);
	for (const [index, key] of keys.entries()) {
		transaction.countValue();
		const item = createItem(
			state,
			collection.type(),
			`${state.label}.items[${index}]`,
			(parent, current) => collection.find(parent, key, current),
		);
		items.push(item);
		const itemState = stateOf(item);
		await loadInto(itemState, await modelOf(itemState, transaction), tree, transaction);
	}
	transaction.deliver(() => {
		state.items = items;
	});
}
