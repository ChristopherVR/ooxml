import type { EngineNode } from './engine-node';

/** A `composite`'s `ar` parameter (width / height), when it declares a usable one. */
export function compositeRatio(node: EngineNode): number | undefined {
	const ratio = Number(node.alg.params.ar);
	return Number.isFinite(ratio) && ratio > 0 ? ratio : undefined;
}
