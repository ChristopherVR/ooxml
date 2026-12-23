/**
 * collaboration-remote-nested.ts: the resources and paints inside the structures a peer sends
 * (a table's cells, a shape's fill, a run's bullet, a chart's series).
 *
 * `collaboration-remote-values.ts` knows the rule of each top-level resource field. Below that a
 * value is recognised by the role its field's name states, as `linked-content.ts` does, so a field
 * added to the model later is checked from the day it is shared: a `...Path`/`...Data`/`...Url`/
 * `...Image`/`...Src` that holds inline data must hold a well-formed `data:` URL, and a colour or
 * gradient must be one (`cssPaint`). A field of numbers holds a number or a word
 * (`number-fields.ts`). Linked addresses pass where a file can link one: each viewer decides about
 * them where it draws.
 */
import { cssPaint } from '../../../color/css-paint';
import { withoutPaletteIndex } from '../../../color/vml-color';
import {
	isAllowedResourceUrl,
	parseDataUrlHeader,
	type ResourceRule,
} from '../../../opc/safe-resource-url';
import { checkedValues } from '../../core/utils/checked-values';
import { numberFieldText } from '../../core/utils/number-fields';
import { RESOURCE_FIELD } from '../../core/utils/resource-fields';
import type { CollaborationMedia } from './collaboration-media';
import { NESTED_RESOURCES } from './collaboration-resource-fields';

/** What decides whether a value is a picture or file of the room itself. */
export type MediaCheck = Pick<CollaborationMedia, 'accepts'>;

const PAINT_FIELD =
	/(?:colou?rs?|gradient|gradient(?:fill)?css|background|foreground|^fill|^stroke)$/iu;

/** What ends an address early in the places an address is written into. */
const NOT_BASE64 = ['"', "'", '(', ')', '\\', '<'];

function isAllowed(value: string, rule: ResourceRule, media: MediaCheck | undefined): boolean {
	if (media?.accepts(value, rule.kind) === true) return true;
	if (!isAllowedResourceUrl(value, rule)) return false;
	return !parseDataUrlHeader(value)?.base64 || !NOT_BASE64.some((mark) => value.includes(mark));
}

function checkedText(
	field: string,
	value: string,
	media: MediaCheck | undefined,
): string | undefined {
	if (PAINT_FIELD.test(field)) {
		// Versions before this one kept the palette index that VML writes behind a colour.
		return value === '' ? value : (cssPaint(value) ?? cssPaint(withoutPaletteIndex(value)));
	}
	const rule = NESTED_RESOURCES.get(field);
	if (rule) return isAllowed(value, rule, media) ? value : undefined;
	if (RESOURCE_FIELD.test(field)) {
		return !/^\s*(?:data|blob):/iu.test(value) || isAllowed(value, { kind: 'file' }, media)
			? value
			: undefined;
	}
	return numberFieldText(field, value);
}

/** Give `record` the fields of `next`, a copy of it with some of them changed or left out. */
export function takeFields(record: Record<string, unknown>, next: Record<string, unknown>): void {
	if (next === record) return;
	for (const field of Object.keys(record)) {
		if (Object.hasOwn(next, field)) record[field] = next[field];
		else delete record[field];
	}
}

/**
 * Leave out every nested resource, paint and number of `record` that is not allowed, in place at
 * the top level and on copies below it (what the room holds is never changed). `skip` names the
 * fields checked elsewhere; `refuse` is told each name of a field left out, once.
 */
export function dropInvalidNested(
	record: Record<string, unknown>,
	skip: ReadonlySet<string>,
	refuse: (field: string) => void,
	media?: MediaCheck,
): void {
	const told = new Set<string>();
	const checked = checkedValues(record, {
		text: (field, text) => checkedText(field, text, media),
		refuse(field) {
			if (!told.has(field)) refuse(field);
			told.add(field);
		},
		skip,
	});
	takeFields(record, checked);
}
