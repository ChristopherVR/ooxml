/**
 * Which shapes a container or list admits. Microsoft's description of custom containers and lists
 * (https://techcommunity.microsoft.com/blog/microsoft_365blog/custom-containers-lists-and-callouts-in-visio-2010/237586):
 *
 * - a shape needs at least one of the required categories, so one without categories is kept out;
 * - a shape with any excluded category is kept out, so one without categories is let in;
 * - list members follow the `msvSDList...` pair of cells, container members the `msvSDContainer...`
 *   pair. Both hold names separated by semicolons, like the shape's own `msvShapeCategories`.
 *
 * Whether names are compared with their case is not described, so a pair that differs only in case
 * is left undecided. Pure text: no formula is evaluated here.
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

/** Whether the lists share a name; `undefined` when they do only if case is ignored. */
function common(left: readonly string[], right: readonly string[]): boolean | undefined {
	const exact = new Set(left);
	if (right.some((name) => exact.has(name))) return true;
	const folded = new Set(left.map((name) => name.toLowerCase()));
	return right.some((name) => folded.has(name.toLowerCase())) ? undefined : false;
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
	const excluded = common(rules.excluded, own);
	if (excluded) return 'excluded';
	const required = rules.required.length ? common(rules.required, own) : true;
	if (required === false) return 'not-required';
	return required && excluded === false ? 'admitted' : undefined;
}
