// Reading a contract's props from a framework's props or component instance.
import type { AnyContract } from './contract';

export function propKeys(contract: Pick<AnyContract, 'props'>): string[] {
	return Object.keys(contract.props);
}

/**
 * Copies the contract's props out of a framework's props or component instance. `undefined`
 * values are copied too (meaning "not provided") unless `definedOnly` drops them.
 */
export function pickProps<P extends object>(
	contract: Pick<AnyContract, 'props'>,
	source: object,
	definedOnly = false,
): P {
	const from = source as Record<string, unknown>;
	const picked: Record<string, unknown> = {};
	for (const key of propKeys(contract)) {
		const value = from[key];
		if (!definedOnly || value !== undefined) picked[key] = value;
	}
	return picked as P;
}
