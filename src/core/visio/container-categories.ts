/**
 * Which shapes a container or list admits. Microsoft's description of custom containers and lists
 * (https://techcommunity.microsoft.com/blog/microsoft_365blog/custom-containers-lists-and-callouts-in-visio-2010/237586):
 *
 * - a shape needs at least one of the required categories, so one without categories is kept out;
 * - a shape with any excluded category is kept out, so one without categories is let in;
 * - list members follow the `msvSDList...` pair of cells, container members the `msvSDContainer...`
 *   pair. Both hold names separated by semicolons, like the shape's own `msvShapeCategories`.
 *
 * Visio 16 compares the names with their case (`list-layout-native.json`). Pure text: no formula is
 * evaluated here.
 */
export interface CategoryRules {
	readonly required: readonly string[];
	readonly excluded: readonly string[];
}
/** `undefined`: the rules or the shape's categories cannot be told. */
export type CategoryVerdict = 'admitted' | 'not-required' | 'excluded' | undefined;

const MAX_LENGTH = 10_000;

/** Category names of a cell's text; `undefined` for text too long to be a category list. */
export function categoryNames(value: string | undefined): readonly string[] | undefined {
	if ((value?.length ?? 0) > MAX_LENGTH) return undefined;
	return (value ?? '')
		.split(';')
		.map((name) => name.trim())
		.filter(Boolean);
}

function common(left: readonly string[], right: readonly string[]): boolean {
	const names = new Set(left);
	return right.some((name) => names.has(name));
}

export function admitsCategories(
	rules: CategoryRules | undefined,
	/** Asked for only when there is a rule; `undefined` when the categories cannot be read. */
	categories: () => readonly string[] | undefined,
): CategoryVerdict {
	if (!rules) return undefined;
	if (!rules.required.length && !rules.excluded.length) return 'admitted';
	const own = categories();
	if (!own) return undefined;
	if (common(rules.excluded, own)) return 'excluded';
	return !rules.required.length || common(rules.required, own) ? 'admitted' : 'not-required';
}
