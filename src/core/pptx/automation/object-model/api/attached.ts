/** Tags and custom XML parts of a presentation, a slide, a layout, a master or a shape. */
import type { PptxTag } from '../../../index';
import { invalid } from '../errors';
import type { CustomXmlEntry, DataOwner } from '../runtime/attached-data';
import { ClientObject } from '../runtime/client-object';
import { queueCall, queueItem, queueResult } from '../runtime/calls';
import type { ObjectMembers } from '../runtime/object-types';
import type { ClientResult } from '../runtime/client-result';
import { ClientCollection } from '../runtime/collection';
import type { DeckTransaction } from '../runtime/deck-transaction';
import { textValue } from '../runtime/values';

export class Tag extends ClientObject {
	/** The key, in capitals. */
	declare readonly key: string;
	declare readonly value: string;

	static readonly members: ObjectMembers<PptxTag> = {
		properties: {
			key: { get: (tag) => tag.name },
			value: { get: (tag) => tag.value },
		},
	};
}

const tagsOf = async (owner: DataOwner, transaction: DeckTransaction) =>
	(await (await transaction.attached()).tags(owner)).entries;

function tagKey(value: unknown): string {
	const key = textValue(value);
	if (!key || key.length > 255) throw invalid('A tag key has 1 to 255 characters');
	return key.toUpperCase();
}

export class TagCollection extends ClientCollection<Tag> {
	static readonly members: ObjectMembers<DataOwner> = {
		properties: {},
		collection: {
			type: () => Tag,
			keys: async (owner, transaction) =>
				(await tagsOf(owner, transaction)).map((tag) => tag.name.toUpperCase()),
			find: async (owner, key, transaction) =>
				(await tagsOf(owner, transaction)).find((tag) => tag.name.toUpperCase() === key),
			keyOf: (id) => id.toUpperCase(),
		},
	};

	/** Adds a tag, or replaces the value of the one with that key. */
	add(key: string, value: string): void {
		queueCall<DataOwner>(
			this,
			'add',
			[key, value],
			async (owner, args, transaction) =>
				(await transaction.editAttached()).setTag(owner, tagKey(args[0]), textValue(args[1])),
			{ keepsDeck: true },
		);
	}

	/** Removes a tag. Nothing happens when there is none with that key. */
	delete(key: string): void {
		queueCall<DataOwner>(
			this,
			'delete',
			[key],
			async (owner, args, transaction) =>
				(await transaction.editAttached()).deleteTag(owner, tagKey(args[0])),
			{ keepsDeck: true },
		);
	}
}

interface CustomXmlModel {
	owner: DataOwner;
	entry: CustomXmlEntry;
}

export class CustomXmlPart extends ClientObject {
	/** The store id. Changing a part another slide uses too makes a copy with an id of its own. */
	declare readonly id: string;
	declare readonly namespaceUri: string;

	static readonly members: ObjectMembers<CustomXmlModel> = {
		properties: {
			id: { get: ({ entry }) => entry.id },
			namespaceUri: { get: ({ entry }) => entry.namespace },
		},
	};

	getXml(): ClientResult<string> {
		return queueResult<CustomXmlModel, string>(this, 'getXml', [], ({ entry }) => entry.xml);
	}

	setXml(xml: string): void {
		queueCall<CustomXmlModel>(
			this,
			'setXml',
			[xml],
			async ({ owner, entry }, args, transaction) =>
				(await transaction.editAttached()).setCustomXml(owner, entry, xmlValue(args[0])),
			{ keepsDeck: true },
		);
	}

	delete(): void {
		queueCall<CustomXmlModel>(
			this,
			'delete',
			[],
			async ({ owner, entry }, _args, transaction) =>
				(await transaction.editAttached()).deleteCustomXml(owner, entry),
			{ keepsDeck: true },
		);
	}
}

const xmlValue = (value: unknown): string => {
	if (typeof value !== 'string') throw invalid('Expected XML as a string');
	return value;
};

/** The parts of an owner, all of them or those of one namespace. */
interface CustomXmlScope {
	owner: DataOwner;
	namespace?: string;
}

const partsOf = async ({ owner, namespace }: CustomXmlScope, transaction: DeckTransaction) =>
	(await (await transaction.attached()).customXml(owner)).entries.filter(
		(entry) => namespace === undefined || entry.namespace === namespace,
	);

const partCollection: ObjectMembers<CustomXmlScope> = {
	properties: {},
	collection: {
		type: () => CustomXmlPart,
		keys: async (scope, transaction) =>
			(await partsOf(scope, transaction)).map((entry) => entry.id),
		find: async (scope, key, transaction) => {
			const attached = await transaction.attached();
			const parts = await partsOf(scope, transaction);
			const entry = attached.findCustomXml(scope.owner, parts, String(key));
			return entry && { owner: scope.owner, entry };
		},
	},
};

export class CustomXmlPartScopedCollection extends ClientCollection<CustomXmlPart> {
	static readonly members = partCollection;

	/** The one part of the namespace. The batch fails when there is none, or more than one. */
	getOnlyItem(): CustomXmlPart {
		return onlyItem(this, 'getOnlyItem', false);
	}

	/** The one part of the namespace, or a null object when there is none, or more than one. */
	getOnlyItemOrNullObject(): CustomXmlPart {
		return onlyItem(this, 'getOnlyItemOrNullObject', true);
	}
}

const onlyItem = (collection: CustomXmlPartScopedCollection, name: string, orNull: boolean) =>
	queueItem<CustomXmlScope, unknown, CustomXmlPart>(collection, CustomXmlPart, name, [], {
		pick: async (scope, _args, transaction) => {
			const parts = await partsOf(scope, transaction);
			return parts.length === 1 && parts[0] ? parts[0].id : null;
		},
		find: (scope, key, transaction) => partCollection.collection?.find(scope, key, transaction),
		orNull,
		missing: () => invalid('The namespace does not have exactly one custom XML part'),
	});

export class CustomXmlPartCollection extends ClientCollection<CustomXmlPart> {
	static readonly members = partCollection;

	add(xml: string): CustomXmlPart {
		return queueItem<CustomXmlScope, unknown, CustomXmlPart>(this, CustomXmlPart, 'add', [xml], {
			pick: async ({ owner }, args, transaction) =>
				(await (await transaction.editAttached()).addCustomXml(owner, xmlValue(args[0]))).id,
			find: (scope, key, transaction) => partCollection.collection?.find(scope, key, transaction),
		});
	}

	getByNamespace(namespaceUri: string): CustomXmlPartScopedCollection {
		return queueItem<CustomXmlScope, string, CustomXmlPartScopedCollection>(
			this,
			CustomXmlPartScopedCollection,
			'getByNamespace',
			[namespaceUri],
			{
				pick: (_scope, args) => textValue(args[0]),
				find: ({ owner }, namespace): CustomXmlScope => ({ owner, namespace }),
			},
		);
	}
}
