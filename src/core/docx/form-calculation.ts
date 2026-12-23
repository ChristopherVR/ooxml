import { firstNumber } from './first-number';
import type { FormField } from './form-field-model';
import { formDropDownIndex } from './form-fields';
import { formNumber, formatNumber } from './form-fill-values';
import { formulaFieldResult } from './formula-field';
import type { TextAnchor } from './text-anchors';

/** A paragraph that holds edges of bookmarks. */
export interface BookmarkedText {
	anchors: readonly TextAnchor[];
	/** Its text between two of them, or undefined when that is not text alone. */
	text(from: number, to: number): string | undefined;
}

/**
 * The first number in the text of a bookmark inside one paragraph, by its name in capitals, as
 * Word's formulas read a bookmark. One around a field, or a name used twice, is left unread.
 */
export function bookmarkNumbers(
	paragraphs: () => Iterable<BookmarkedText>,
): (name: string) => number | undefined {
	type Range = { from: number; to: number; text: BookmarkedText['text'] };
	let ranges: Map<string, Range | undefined> | undefined;
	const read = () => {
		const found = new Map<string, Range | undefined>();
		for (const { anchors, text } of paragraphs()) {
			const ends = new Map<string, number>();
			for (const { name, edge, offset } of anchors)
				if (edge === 'end' && !ends.has(name)) ends.set(name, offset);
			for (const { name, edge, offset: from } of anchors) {
				if (edge !== 'start') continue;
				const to = ends.get(name) ?? 0;
				const key = name.toUpperCase();
				found.set(key, from < to && !found.has(key) ? { from, to, text } : undefined);
			}
		}
		return found;
	};
	return (name) => {
		const range = (ranges ??= read()).get(name);
		const text = range?.text(range.from, range.to);
		return text === undefined ? undefined : firstNumber(text);
	};
}

export interface FormOperand {
	field: FormField;
	/** Undefined when a plain numeric value cannot be read or written safely. */
	text?: string | undefined;
	locale?: string | undefined;
}

/** ECMA-376 17.16.10. A calculated text field holds its expression in
 * w:default. Resolve each named operand once across the whole form, in
 * dependency order, without treating an old result as a successful calculation.
 * `bookmark` reads a name (in capitals) that no field has. */
export function calculateFormText<T extends FormOperand>(
	fields: readonly T[],
	bookmark?: (name: string) => number | undefined,
): Map<T, string> {
	const names = new Map<string, T | undefined>();
	for (const item of fields) {
		const key = item.field.name?.toUpperCase();
		if (key) names.set(key, names.has(key) ? undefined : item);
	}
	const updates = new Map<T, string>();
	const values = new Map<T, number | undefined>();
	function resolve(item: T, depth: number): number | undefined {
		if (values.has(item)) return values.get(item);
		if (depth >= 64) return undefined;
		// If a formula reaches itself, this sentinel invalidates the whole chain.
		values.set(item, undefined);
		const { field, locale } = item;
		const input = field.textInput;
		let value: number | undefined;
		if (field.kind === 'dropDown') {
			const at = formDropDownIndex(field);
			const choice = at === undefined ? undefined : field.dropDown?.entries[at];
			if (choice) value = formNumber(choice, '', locale);
		} else if (field.kind === 'text' && item.text !== undefined) {
			if (input?.type === 'calculated') {
				const expression = input.default?.trim();
				if (
					!expression ||
					expression.length > 4096 ||
					expression.includes('\\') ||
					field.enabled === false
				)
					return undefined;
				const result = formulaFieldResult(
					expression.startsWith('=') ? expression : '=' + expression,
					(name) => {
						const target = names.get(name);
						const number = names.has(name)
							? target && resolve(target, depth + 1)
							: bookmark?.(name);
						return number === undefined ? undefined : [number];
					},
				);
				if (result === undefined || !Number.isFinite(Number(result))) return undefined;
				value = Number(result);
				const shown = input.format ? formatNumber(value, input.format, locale) : result;
				if (!shown || (input.maxLength && shown.length > input.maxLength)) return undefined;
				if (shown !== item.text) updates.set(item, shown);
			} else if (!input?.type || input.type === 'regular' || input.type === 'number') {
				value = formNumber(item.text, input?.format, locale);
			}
		}
		values.set(item, value);
		return value;
	}
	for (const item of fields) if (item.field.textInput?.type === 'calculated') resolve(item, 0);
	return updates;
}
