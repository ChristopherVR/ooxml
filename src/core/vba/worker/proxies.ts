/**
 * Host object proxies in the Worker: one object per page id, built from the class surface the
 * load declared. A member the class does not declare raises error 438 here, without a round trip;
 * every other access is sent to the page, which checks it again and runs the product's code.
 * Proxies answer with Promises (`async: true`), which the interpreter awaits.
 */
import {
	EMPTY,
	MISSING,
	NULL,
	VbaRuntimeError,
	convert,
	hostClass,
	VT,
	type MemberDef,
	type Value,
	type VbaObject,
} from 'vba-interpreter/runtime';
import type { VbaHostClass, VbaHostMember, VbaHostRequest } from '../run/protocol';
import type { VbaWireArray, VbaWireObject, VbaWireValue } from '../run/wire';
import { toValue, toWire, type ObjectTable } from './values';

/** Sends one member request to the page and resolves its answer. */
export type HostCall = (request: VbaHostRequest) => Promise<VbaWireValue | undefined>;

interface Handle {
	readonly id: string;
}

const CONVERSIONS = { text: VT.String, long: VT.Long, flag: VT.Boolean } as const;

/** The most proxies one Worker keeps (the page bounds its own table the same way). */
const MAX_PROXIES = 100_000;

export class ProxyTable implements ObjectTable {
	readonly #factories = new Map<string, (state: Handle) => VbaObject>();
	readonly #byId = new Map<string, VbaObject>();
	readonly #ids = new WeakMap<VbaObject, VbaWireObject>();

	constructor(
		classes: readonly VbaHostClass[],
		readonly call: HostCall,
	) {
		for (const cls of classes) this.#factories.set(cls.name.toLowerCase(), this.#factory(cls));
	}

	proxy(object: VbaWireObject): VbaObject | null {
		if (object.id === null) return null;
		const known = this.#byId.get(object.id);
		if (known) return known;
		const factory =
			object.class === undefined ? undefined : this.#factories.get(object.class.toLowerCase());
		if (!factory) throw new VbaRuntimeError(424, 'Object required');
		if (this.#byId.size >= MAX_PROXIES)
			throw new VbaRuntimeError(7, 'Out of memory: the macro holds too many application objects.');
		const proxy: VbaObject = {
			...factory({ id: object.id }),
			async: true,
			identity: () => object.id,
		};
		this.#byId.set(object.id, proxy);
		this.#ids.set(proxy, {
			t: 'object',
			id: object.id,
			...(object.class ? { class: object.class } : {}),
		});
		return proxy;
	}

	idOf(object: VbaObject): VbaWireObject | undefined {
		return this.#ids.get(object);
	}

	async #send(request: VbaHostRequest): Promise<Value> {
		const answer = await this.call(request);
		return answer === undefined ? EMPTY : toValue(answer, this);
	}

	#factory(cls: VbaHostClass): (state: Handle) => VbaObject {
		const members: Record<string, MemberDef<Handle>> = {};
		const wire = (values: readonly Value[]) => values.map((value) => toWire(value, this));
		/** A value for a member that converts it, as an assignment to a variable of that type does. */
		const converted = (value: Value, as: VbaHostMember['as']): VbaWireValue => {
			const one = (item: Value) =>
				as && item.vt !== NULL.vt && item !== MISSING ? convert(CONVERSIONS[as], item) : item;
			if (!as || value.vt !== VT.Array) return toWire(one(value), this);
			// Bounded as a whole first, then item by item.
			const array = toWire(value, this) as VbaWireArray;
			return { ...array, items: value.v.data.map((item) => toWire(one(item), this)) };
		};
		for (const member of cls.members) {
			const def: { -readonly [K in keyof MemberDef<Handle>]: MemberDef<Handle>[K] } = {};
			const name = member.name;
			if (member.get)
				def.get = (self, args) =>
					this.#send({ object: self.id, op: 'get', member: name, args: wire(args) });
			if (member.call)
				def.call = (self, args) => {
					const [first, ...rest] = args;
					return this.#send({
						object: self.id,
						op: 'call',
						member: name,
						args: first ? [converted(first, member.as), ...wire(rest)] : [],
					});
				};
			if (member.let)
				def.let = async (self, args, value) => {
					await this.#send({
						object: self.id,
						op: 'let',
						member: name,
						args: wire(args),
						value: converted(value, member.as),
					});
				};
			if (member.set)
				def.set = async (self, args, value) => {
					await this.#send({
						object: self.id,
						op: 'set',
						member: name,
						args: wire(args),
						value: toWire(value, this),
					});
				};
			if (member.params) def.params = member.params;
			if (member.required !== undefined) def.required = member.required;
			members[name] = def;
		}
		const send = this.#send.bind(this);
		return hostClass<Handle>({
			name: cls.name,
			members,
			...(cls.defaultMember ? { defaultMember: cls.defaultMember } : {}),
			...(cls.enumerable
				? {
						async *enumerate(self: Handle) {
							const items = await send({ object: self.id, op: 'enumerate', member: '', args: [] });
							if (items.vt !== 8192) throw new VbaRuntimeError(438);
							yield* items.v.data;
						},
					}
				: {}),
		});
	}
}
