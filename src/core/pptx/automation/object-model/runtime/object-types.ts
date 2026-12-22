/** How a class of the object model describes itself, and what one of its objects remembers. */
import type { PowerPointApiError } from '../errors';
import type { RequestContext } from '../request-context';
import type { ClientObject } from './client-object';
import type { DeckTransaction } from './deck-transaction';
import type { RequestQueue } from './request-queue';

export type Awaitable<T> = T | Promise<T>;

export interface PropertyMember<M> {
	get(model: M, transaction: DeckTransaction): Awaitable<unknown>;
	/** Absent for a read-only property. */
	set?(model: M, value: unknown, transaction: DeckTransaction): Awaitable<void>;
}

export interface NavigationMember<M> {
	type: () => ClientObjectClass;
	/** The model of the object behind the property. Throws when this one has none. */
	get(model: M, transaction: DeckTransaction): unknown;
}

export interface CollectionMembers<M> {
	type: () => ClientObjectClass;
	/** The key of every item, in order. */
	keys(model: M, transaction: DeckTransaction): Awaitable<readonly unknown[]>;
	find(model: M, key: unknown, transaction: DeckTransaction): unknown;
	/** The key an id from the script stands for, when they differ; undefined when there is none. */
	keyOf?(id: string, transaction: DeckTransaction): Awaitable<unknown>;
	missing?(id: string): PowerPointApiError;
}

export interface ObjectMembers<M> {
	properties: Record<string, PropertyMember<M>>;
	navigation?: Record<string, NavigationMember<M>>;
	collection?: CollectionMembers<M>;
}

/** What a batch hangs on: the queue its calls go to. */
export interface ClientContext {
	readonly queue: RequestQueue;
	/** What scripts see as `context`. */
	facade(): RequestContext;
}

export interface ObjectState {
	context: ClientContext;
	members: ObjectMembers<never>;
	/** How the script reached the object, such as `presentation.slides.getItemAt(0)`. */
	label: string;
	/** How many calls the object is away from the presentation. */
	depth: number;
	/** Finds the model, null for a null object or one that is gone. */
	locate(transaction: DeckTransaction): Promise<unknown>;
	loaded: Map<string, unknown>;
	children: Map<string, ClientObject>;
	items?: ClientObject[];
	isNull?: boolean;
}

export type ClientObjectClass<T extends ClientObject = ClientObject> = (new (
	state: ObjectState,
) => T) & { readonly members: ObjectMembers<never> };
