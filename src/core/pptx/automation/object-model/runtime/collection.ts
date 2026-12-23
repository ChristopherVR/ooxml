import { notFound } from '../errors';
import type { ClientResult } from './client-result';
import { ClientObject } from './client-object';
import { collectionOf, queueItem, queueResult } from './calls';
import type { ClientObjectClass } from './object-types';
import { indexValue, textValue } from './values';

/** Items that are loaded together, and their count. */
export abstract class CountedCollection<T extends ClientObject> extends ClientObject {
	/** The items the last load brought back. */
	declare readonly items: readonly T[];

	getCount(): ClientResult<number> {
		const collection = collectionOf<unknown>(this);
		return queueResult<unknown, number>(
			this,
			'getCount',
			[],
			async (model, _args, transaction) => (await collection.keys(model, transaction)).length,
		);
	}
}

/** Items that are found by position too. */
export abstract class IndexedCollection<T extends ClientObject> extends CountedCollection<T> {
	/** The item at a zero-based position. The batch fails when it is out of range. */
	getItemAt(index: number): T {
		const collection = collectionOf<unknown>(this);
		return queueItem<unknown, unknown, T>(this, itemType<T>(this), 'getItemAt', [index], {
			pick: async (model, [position], transaction) => {
				const keys = await collection.keys(model, transaction);
				return keys[indexValue(position, keys.length)];
			},
			find: (model, key, transaction) => collection.find(model, key, transaction),
		});
	}
}

/** The methods most collections have: items by id and by position, and their count. */
export abstract class ClientCollection<T extends ClientObject> extends IndexedCollection<T> {
	/** The item with an id. The batch fails when there is none. */
	getItem(id: string): T {
		return itemById<T>(this, 'getItem', id, false);
	}

	/** The item with an id, or an object whose `isNullObject` is true. */
	getItemOrNullObject(id: string): T {
		return itemById<T>(this, 'getItemOrNullObject', id, true);
	}
}

const itemType = <T extends ClientObject>(collection: ClientObject) =>
	collectionOf<unknown>(collection).type() as unknown as ClientObjectClass<T>;

function itemById<T extends ClientObject>(
	object: ClientObject,
	name: string,
	id: string,
	orNull: boolean,
): T {
	const collection = collectionOf<unknown>(object);
	return queueItem<unknown, unknown, T>(object, itemType<T>(object), name, [id], {
		pick: async (model, [value], transaction) => {
			const wanted = textValue(value);
			const key = collection.keyOf ? await collection.keyOf(wanted, transaction) : wanted;
			return (await collection.keys(model, transaction)).includes(key) ? key : null;
		},
		find: (model, key, transaction) => collection.find(model, key, transaction),
		orNull,
		missing: () => collection.missing?.(id) ?? notFound(`There is no item "${id.slice(0, 100)}"`),
	});
}
