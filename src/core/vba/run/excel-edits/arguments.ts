// How the recorded members read their arguments: optional ones, enumeration codes and flags, with
// the run-time errors Excel raises for a missing or an unknown one.
import { numeric } from '../excel-format-values';
import { flag as truth } from '../excel-font-values';
import { VbaHostError } from '../host-objects';
import type { VbaWireValue } from '../wire';

export type Argument = VbaWireValue | undefined;

export const given = (arg: Argument): arg is VbaWireValue => !!arg && arg.t !== 'missing';

/** The number of an enumeration argument, or `fallback` when it is omitted. */
export function code(arg: Argument, fallback?: number): number {
	if (given(arg)) return Math.trunc(numeric(arg));
	if (fallback === undefined) throw new VbaHostError(449);
	return fallback;
}

export const flag = (arg: Argument, fallback = false): boolean =>
	given(arg) ? truth(arg) : fallback;

/** One of the listed codes; any other raises 1004, as in Excel. */
export function choose<T>(value: number, choices: ReadonlyMap<number, T>): T {
	const choice = choices.get(value);
	if (choice === undefined) throw new VbaHostError(1004);
	return choice;
}

export function text(arg: Argument): string {
	if (!given(arg)) throw new VbaHostError(449);
	if (arg.t === 'string') return arg.v;
	if (arg.t === 'boolean') return arg.v ? 'TRUE' : 'FALSE';
	return String(numeric(arg));
}

/** Refuses a form of a member that this host does not carry out, naming it. */
export const unsupported = (what: string): VbaHostError =>
	new VbaHostError(445, `${what} is not supported.`);

export const TRUE: VbaWireValue = { t: 'boolean', v: true };
export const NULL: VbaWireValue = { t: 'null' };
export const boolean = (v: boolean): VbaWireValue => ({ t: 'boolean', v });
export const double = (v: number): VbaWireValue => ({ t: 'double', v });
