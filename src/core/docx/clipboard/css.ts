/** CSS reading for Word's clipboard HTML: inline declarations, its stylesheet and its lengths. */

import { splitOutsideQuotes } from '../../text/css-rules';

export { parseDeclarations, readStyleRules, type CssRule } from '../../text/css-rules';

/** Serialises declarations back to an inline style. */
export function serializeDeclarations(declarations: ReadonlyMap<string, string>): string {
	return [...declarations].map(([name, value]) => `${name}:${value}`).join(';');
}

/** A CSS escape's character: U+FFFD for what is none (CSS Syntax 3, 4.3.7). */
function escapedCharacter(hex: string): string {
	const code = parseInt(hex, 16);
	const valid = code > 0 && code <= 0x10ffff && (code < 0xd800 || code > 0xdfff);
	return valid ? String.fromCodePoint(code) : '\ufffd';
}

/** A CSS string or identifier value without its quotes and escapes (`"%1\)"` is `%1)`). */
export function cssStringValue(value: string): string {
	const trimmed = value.trim();
	const quoted = /^(["'])(.*)\1$/s.exec(trimmed);
	const body = quoted ? quoted[2]! : trimmed;
	return body.replace(/\\([0-9a-f]{1,6}\s?|.)/gi, (_whole, escaped: string) =>
		/^[0-9a-f]+\s?$/i.test(escaped) && escaped.trim().length > 1
			? escapedCharacter(escaped)
			: escaped,
	);
}

const POINTS_PER_UNIT: Record<string, number> = {
	pt: 1,
	in: 72,
	cm: 72 / 2.54,
	mm: 72 / 25.4,
	pc: 12,
	px: 0.75,
};

/** A length (`.25in`, `-18.0pt`, `1.0cm`) in points, or `undefined` for other values. */
export function cssPoints(value: string | undefined): number | undefined {
	const match = /^\s*(-?(?:\d+(?:\.\d*)?|\.\d+))\s*(pt|in|cm|mm|pc|px)?\s*$/i.exec(value ?? '');
	if (!match) return undefined;
	const number = Number(match[1]);
	if (!Number.isFinite(number)) return undefined;
	if (!match[2]) return number === 0 ? 0 : undefined;
	return number * POINTS_PER_UNIT[match[2].toLowerCase()]!;
}

/** A length in whole twips. */
export function cssTwips(value: string | undefined): number | undefined {
	const points = cssPoints(value);
	return points === undefined ? undefined : Math.round(points * 20);
}

/** The first family of a `font-family` list, unquoted. */
export function firstFontFamily(value: string | undefined): string | undefined {
	const first = value ? cssStringValue(splitOutsideQuotes(value, ',')[0] ?? '') : '';
	return first || undefined;
}
