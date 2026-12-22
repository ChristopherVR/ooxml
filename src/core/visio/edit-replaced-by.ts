import { fail } from './package-common';

/** The shape that takes the place of a deleted one: comments and data links go over to it. */
export interface VisioReplacedBy {
	pageId: string;
	shapeId: string;
}
const canonical = (value: unknown, pattern: RegExp): value is string =>
	typeof value === 'string' && pattern.test(value) && Number(value) <= 0xffffffff;

/** Copy and validate the `replacedBy` of a deletion, which may come from a tool or a host. */
export function snapshotReplacedBy(value: unknown): { replacedBy?: VisioReplacedBy } {
	if (value === undefined) return {};
	const { pageId, shapeId } = (value ?? {}) as Record<string, unknown>;
	if (!canonical(pageId, /^(?:0|[1-9]\d{0,9})$/) || !canonical(shapeId, /^[1-9]\d{0,9}$/))
		return fail('INVALID_EDIT', 'A replacement needs a canonical page ID and shape ID.');
	return { replacedBy: { pageId, shapeId } };
}
