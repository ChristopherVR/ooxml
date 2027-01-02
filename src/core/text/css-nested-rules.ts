// The rules that `readStyleRules` skips: those inside other blocks of a style sheet. Apart from
// `css-rules`, which every reader of HTML loads, because only few of them ask what was skipped.

import type { CssRule } from './css-rules';

/** A rule that `readStyleRules` leaves out because of the blocks around or within it. */
export interface NestedCssRule extends CssRule {
	/** The at-rules around it, outermost first, white space collapsed (`@media print`). */
	conditions: string[];
}

/** Blocks within blocks that are followed; deeper ones are read as if they were directly in it. */
const MAX_NESTING = 16;

/**
 * The rules inside other blocks (`@media`, `@supports`, rules within rules), in order, in one
 * linear scan; at most `maxRules`. They are for telling what may have been missed, not for
 * applying: a selector within another is listed as written. `sheets` and `parseDeclarations` are
 * those of `css-rules`, which this module does not import, to stay a small part of its own.
 */
export function readNestedStyleRules(
	sheets: readonly string[],
	maxRules: number,
	parseDeclarations: (style: string) => Map<string, string>,
): NestedCssRule[] {
	const rules: NestedCssRule[] = [];
	for (const css of sheets) {
		const open: { selector: string; conditions: string[] }[] = [];
		let depth = 0;
		let start = 0;
		let nested = false;
		let quote = '';
		for (let index = 0; index < css.length; index++) {
			const char = css[index];
			if (char === '\\') index++;
			else if (quote) {
				if (char === quote || char === '\n') quote = '';
			} else if (char === '"' || char === "'") quote = char;
			else if (char === '{' || char === '}') {
				const text = css.slice(start, index);
				start = index + 1;
				const own = char === '{' ? text.slice(0, text.lastIndexOf(';') + 1) : text;
				const block = open.at(-1);
				if (char === '{' && depth > 0) nested = true;
				if (block && nested && own.trim()) {
					if (rules.length >= maxRules) return rules;
					rules.push({ ...block, declarations: parseDeclarations(own) });
				}
				if (char === '{') {
					depth++;
					if (open.length < MAX_NESTING) {
						const prelude = text.slice(own.length).replace(/\s+/g, ' ').trim();
						const conditions = block?.conditions ?? [];
						open.push(
							prelude.startsWith('@')
								? { selector: block?.selector ?? '', conditions: [...conditions, prelude] }
								: { selector: prelude, conditions },
						);
					}
				} else if (depth > 0) {
					depth--;
					if (open.length > depth) open.pop();
					if (depth === 0) nested = false;
				}
			}
		}
		// A block that is not closed ends with the sheet, and `readStyleRules` leaves it out.
		const last = open.at(-1);
		const rest = last && css.slice(start);
		if (last && rest?.trim() && rules.length < maxRules)
			rules.push({ ...last, declarations: parseDeclarations(rest) });
	}
	return rules;
}
