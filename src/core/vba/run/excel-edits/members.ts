// One recorded member and what answers it. A class's members are declared once, and each handler
// gets the functions of its own range or sheet from the same table when a macro first asks.
import { VbaHostError, type VbaHostHandler } from '../host-objects';
import type { VbaHostMember } from '../protocol';
import type { VbaWireValue } from '../wire';

type Result = VbaWireValue | undefined;

export interface Member {
	get?(args: readonly VbaWireValue[], run?: AbortSignal): VbaWireValue;
	/** `base` runs the base host's own answer, for the cases it already covers. */
	let?(
		value: VbaWireValue,
		args: readonly VbaWireValue[],
		base: () => void,
		run?: AbortSignal,
	): void;
	/** A method, called as a statement or read as a function. */
	run?(args: readonly VbaWireValue[], base: () => Result, run?: AbortSignal): Result;
}
export type Members = Readonly<Record<string, Member>>;

export const property = (name: string): VbaHostMember => ({ name, get: true, let: true });
export const properties = (names: string): VbaHostMember[] => names.split(' ').map(property);
export const reading = (name: string, params = ''): VbaHostMember => ({
	name,
	get: true,
	params: params ? params.split(' ') : [],
});
/** A method that answers True, so an expression may read it as well. */
export const method = (name: string, params = '', required = 0): VbaHostMember => ({
	name,
	get: true,
	call: true,
	params: params ? params.split(' ') : [],
	required,
});

/** Completes `handler` with the answers of `own`; the rest stays with the base host. */
export function complete<T extends VbaHostHandler>(handler: T, own: () => Members): T {
	const { get, let: assign, call } = handler;
	let members: Members | undefined;
	const find = (name: string): Member | undefined => {
		members ??= own();
		return Object.hasOwn(members, name) ? members[name] : undefined;
	};
	const missing = (): never => {
		throw new VbaHostError(438);
	};
	handler.get = (name, args, signal) => {
		const member = find(name);
		if (member?.get) return member.get(args, signal);
		if (member?.run) return member.run(args, () => undefined, signal) ?? { t: 'empty' };
		return get ? get.call(handler, name, args, signal) : missing();
	};
	handler.let = (name, args, value, signal) => {
		const base = () => void (assign ? assign.call(handler, name, args, value, signal) : missing());
		const member = find(name);
		return member?.let ? member.let(value, args, base, signal) : base();
	};
	handler.call = (name, args, signal) => {
		const base = () => (call ? call.call(handler, name, args, signal) : missing()) as Result;
		const member = find(name);
		if (member?.run) return member.run(args, base, signal);
		return member?.get ? member.get(args, signal) : base();
	};
	return handler;
}
