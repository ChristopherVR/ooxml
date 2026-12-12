/** Resolve references to local VML shape definitions. A duplicate name is
 * ambiguous even if the enclosing group also has a definition for it. */
export type VmlTypeLookup<T> = (reference: string | null | undefined) => T | undefined;

export function vmlTypes<T>(
	definitions: readonly T[],
	idOf: (item: T) => string | null | undefined,
	parent?: VmlTypeLookup<T>,
): VmlTypeLookup<T> {
	const types = new Map<string, T | undefined>();
	for (const def of definitions) {
		const id = idOf(def);
		if (id) types.set(`#${id}`, types.has(`#${id}`) ? undefined : def);
	}
	return (ref) => {
		if (!ref?.startsWith('#')) return;
		return types.has(ref) ? types.get(ref) : parent?.(ref);
	};
}
