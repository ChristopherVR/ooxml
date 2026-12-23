/**
 * number-fields.ts: numbers of a model that are written into a style as text.
 *
 * A model can come from a shared document or from what a host saved, where a field declared as a
 * number can hold any text. A style written as text would take that text over as it is, so each
 * number field holds a number, or one of the words some of them take instead (`med`, `outEnd`,
 * `210mm`, the name of a guide), before a style is written from it.
 */
import { checkedValues } from './checked-values';

/** The last word of a camel-case name that says a number, e.g. `size` in `fontSize`. */
const NUMBER_NAME =
	/(?:^| )(?:[xyzltrbwh]\d?|[cstk][xy]|(?:size|width|height|radius|rad|ang|angle|rotation|rot|direction|distance|dist|offset|off|position|pos|opacity|blur|indent|weight|amount|amt|hue|sat|saturation|lum|luminance|lightness|bright|brightness|contrast|alpha|mod|fix|repl|temp|temperature|transparency|threshold|bi level|emu|pt|px|adj\d?|scale|reduction|zoom|tint|shade|percent|pct|ratio|limit|left|right|top|bottom|count|delay|duration|dur|ms|deg|spacing|margin|inset|crop|kerning|baseline|exact|space|span|cycle|spoke|dpi|perspective|thickness|overlap|explosion|fraction|volume|speed|depth|priority|edge|accel|decel|abs|pressure|timestamp|magnitude|index|idx)s?|opacities|radii)(?: (?:by|from|to|before|after|[xyz]))?$/u;

/** One number or word: nothing that ends a value, starts another one or calls a function. */
const ONE_WORD = /^[\w.%+\- ]*$/u;

/** Whether the name of a model field says that it holds a number (or a list of them). */
export const isNumberField = (name: string): boolean =>
	NUMBER_NAME.test(name.replace(/[A-Z]/gu, ' $&').toLowerCase());

/** `text` when it may stand in `field`: any text may, unless the field is one of numbers. */
export const numberFieldText = (field: string, text: string): string | undefined =>
	ONE_WORD.test(text) || !isNumberField(field) ? text : undefined;

const BOX = ['x', 'y', 'width', 'height'] as const;
const OPTIONAL = ['rotation', 'skewX', 'skewY', 'opacity'] as const;

/**
 * `element` with a finite number in every field its box is drawn from: 0 for a place or size that
 * is not one, and no turn or opacity. `element` itself when all are numbers already, as they are in
 * every model read from a file. `refuse` is told each field that was changed.
 */
export function withFiniteGeometry<T extends object>(
	element: T,
	refuse?: (field: string) => void,
): T {
	const record = element as Record<string, unknown>;
	let copy: Record<string, unknown> | undefined;
	const change = (field: string, next: number | undefined): void => {
		copy ??= { ...record };
		if (next === undefined) delete copy[field];
		else copy[field] = next;
	};
	for (const field of [...BOX, ...OPTIONAL]) {
		const value = record[field];
		if (value === undefined || value === null || Number.isFinite(value)) continue;
		const number = typeof value === 'string' && value.trim() !== '' ? Number(value) : Number.NaN;
		if (Number.isFinite(number)) {
			change(field, number);
			continue;
		}
		change(field, (BOX as readonly string[]).includes(field) ? 0 : undefined);
		refuse?.(field);
	}
	return (copy ?? record) as T;
}

/** {@link withFiniteGeometry} for a list and, inside its groups, for their children. */
function withFiniteElements(elements: unknown[]): unknown[] {
	let copy: unknown[] | undefined;
	elements.forEach((element, index) => {
		if (typeof element !== 'object' || element === null) return;
		let next = withFiniteGeometry(element) as { children?: unknown };
		if (Array.isArray(next.children)) {
			const children = withFiniteElements(next.children);
			if (children !== next.children) next = { ...next, children };
		}
		if (next !== element) (copy ??= [...elements])[index] = next;
	});
	return copy ?? elements;
}

/**
 * A slide, or a list of its animations, as a style or stylesheet may be written from it: every
 * number field holds a number or a word. The same object when nothing had to change.
 */
export function withNumberFields<T extends object>(model: T): T {
	const { elements } = model as { elements?: unknown };
	let next = model;
	if (Array.isArray(elements)) {
		// The boxes first: a place that is no number becomes 0 there, and would only be missing below.
		const finite = withFiniteElements(elements);
		if (finite !== elements) next = { ...model, elements: finite };
	}
	return checkedValues(next, { text: numberFieldText, keepsInstances: true });
}
