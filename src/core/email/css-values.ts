// CSS values of mail HTML: lengths, font sizes and families, colours, borders and box sides, in
// points. Only what a mail body uses is read; anything else is `undefined` and ignored.

import { splitOutsideQuotes } from '../text/css-rules';
import { parseCssColorHex } from '../text/html-tokens';

/** A width in points, or a percentage of the containing width. */
export type CssWidth = { pt: number } | { percent: number };

export interface EmailBorder {
	/** Points. */
	width: number;
	/** `RRGGBB`. */
	color: string;
	style: 'solid' | 'dashed' | 'dotted' | 'double';
}

const POINTS: Readonly<Record<string, number>> = {
	pt: 1,
	px: 0.75,
	in: 72,
	cm: 72 / 2.54,
	mm: 72 / 25.4,
	pc: 12,
};

/** A length in points; `em` and `rem` against `size`. Unitless numbers are pixels (as HTML attributes are). */
export function cssLength(value: string | undefined, size = 12): number | undefined {
	const match =
		/^\s*(-?(?:\d{1,6}(?:\.\d{0,4})?|\.\d{1,4}))\s*(pt|px|in|cm|mm|pc|em|rem)?\s*$/i.exec(
			value ?? '',
		);
	if (!match) return undefined;
	const number = Number(match[1]);
	const unit = (match[2] ?? 'px').toLowerCase();
	const points = unit === 'em' || unit === 'rem' ? number * size : number * POINTS[unit]!;
	return Number.isFinite(points) ? points : undefined;
}

/** A `width` value: a length or a percentage. */
export function cssWidth(value: string | undefined, size = 12): CssWidth | undefined {
	const percent = /^\s*(\d{1,4}(?:\.\d{0,4})?)\s*%\s*$/.exec(value ?? '');
	if (percent) {
		const number = Number(percent[1]);
		return number > 0 ? { percent: Math.min(number, 100) } : undefined;
	}
	const points = cssLength(value, size);
	return points !== undefined && points > 0 ? { pt: Math.min(points, 20_000) } : undefined;
}

const KEYWORD_SIZES: Readonly<Record<string, number>> = {
	'xx-small': 7,
	'x-small': 7.5,
	small: 10,
	medium: 12,
	large: 13.5,
	'x-large': 18,
	'xx-large': 24,
	'xxx-large': 36,
};

/** A `font-size` in points against the parent's `size`; clamped to 0 to 200 points. */
export function cssFontSize(value: string | undefined, size: number): number | undefined {
	const text = (value ?? '').trim().toLowerCase();
	if (!text) return undefined;
	let points: number | undefined = KEYWORD_SIZES[text];
	if (text === 'smaller') points = size / 1.2;
	else if (text === 'larger') points = size * 1.2;
	const percent = /^(\d{1,4}(?:\.\d{0,4})?)%$/.exec(text);
	if (percent) points = (size * Number(percent[1])) / 100;
	points ??= cssLength(text, size);
	return points === undefined || points < 0 ? undefined : Math.min(points, 200);
}

/** `<font size="1..7">`, and `+n` / `-n` from 3, in points. */
const FONT_ELEMENT_SIZES = [7.5, 10, 12, 13.5, 18, 24, 36];
export function fontElementSize(value: string | undefined): number | undefined {
	const match = /^\s*([+-]?)(\d)\s*$/.exec(value ?? '');
	if (!match) return undefined;
	const number = Number(match[2]);
	const step = match[1] === '+' ? 3 + number : match[1] === '-' ? 3 - number : number;
	return FONT_ELEMENT_SIZES[Math.min(Math.max(step, 1), 7) - 1];
}

/** The families of a `font-family` list, unquoted, at most eight. */
export function cssFamilies(value: string | undefined): string[] {
	if (!value) return [];
	return splitOutsideQuotes(value, ',')
		.map((name) =>
			name
				.trim()
				.replace(/^(["'])(.*)\1$/, '$2')
				.trim(),
		)
		.filter((name) => name && name.length <= 64 && !/[;{}<>]/.test(name))
		.slice(0, 8);
}

/** A colour as `RRGGBB`; `transparent` and fully transparent colours are `undefined`. */
export const cssColor = (value: string | undefined): string | undefined =>
	value ? parseCssColorHex(value) : undefined;

/** White-space separated tokens, parentheses kept together (`rgb(1, 2, 3)`). */
export function cssTokens(value: string): string[] {
	// No value a mail body needs is longer; the cap keeps the scan cheap on hostile input.
	if (value.length > 512) return [];
	return value.match(/[^\s(]+(?:\([^)]*\))?|\([^)]*\)/g) ?? [];
}

/**
 * The first `url()` of a CSS value and the value without it. Read with `indexOf`, so a
 * multi-megabyte `data:` URL costs one pass.
 */
export function cssUrl(value: string): { url?: string; rest: string } {
	const lower = value.toLowerCase();
	const start = lower.indexOf('url(');
	if (start < 0) return { rest: value };
	let at = start + 4;
	while (value[at] === ' ') at++;
	const quote = value[at] === '"' || value[at] === "'" ? value[at]! : '';
	const open = quote ? at + 1 : at;
	const close = quote ? value.indexOf(quote, open) : value.indexOf(')', open);
	if (close < 0) return { rest: value.slice(0, start) };
	const end = quote ? value.indexOf(')', close) : close;
	const url = value.slice(open, close).trim();
	const rest = `${value.slice(0, start)} ${end < 0 ? '' : value.slice(end + 1)}`;
	return { ...(url && { url }), rest };
}

/** The colour of a `background` shorthand, and whether it names a picture (never fetched). */
export function cssBackground(value: string): { color?: string; image: boolean; url?: string } {
	const { url, rest } = cssUrl(value);
	const image = url !== undefined || /url\s*\(/i.test(rest);
	const found = url !== undefined ? { image, url } : { image };
	for (const token of cssTokens(rest)) {
		const color = cssColor(token);
		if (color) return { ...found, color };
	}
	return found;
}

const BORDER_STYLES = new Set([
	'none',
	'hidden',
	'solid',
	'dashed',
	'dotted',
	'double',
	'groove',
	'ridge',
	'inset',
	'outset',
]);
const BORDER_WIDTHS: Readonly<Record<string, number>> = { thin: 0.75, medium: 2.25, thick: 3.75 };

/** One edge's parts as a shorthand (`solid #ccc 1pt`) sets them. */
export interface BorderParts {
	width?: number;
	style?: string;
	color?: string;
}

export function cssBorderParts(value: string, size: number): BorderParts {
	const parts: BorderParts = {};
	for (const token of cssTokens(value.toLowerCase())) {
		if (BORDER_STYLES.has(token)) parts.style = token;
		else if (BORDER_WIDTHS[token] !== undefined) parts.width = BORDER_WIDTHS[token];
		else {
			const width = cssLength(token, size);
			if (width !== undefined) parts.width = Math.max(0, width);
			else {
				const color = cssColor(token);
				if (color) parts.color = color;
			}
		}
	}
	return parts;
}

/** A border as drawn, or `undefined` when its style or width shows nothing. */
export function resolvedBorder(parts: BorderParts, textColor: string): EmailBorder | undefined {
	const style = parts.style ?? 'none';
	if (style === 'none' || style === 'hidden') return undefined;
	const width = Math.min(parts.width ?? 2.25, 50);
	if (!(width > 0)) return undefined;
	return {
		width,
		color: parts.color ?? textColor,
		style: style === 'dashed' || style === 'dotted' || style === 'double' ? style : 'solid',
	};
}

/** The one to four values of `margin`, `padding`, `border-width` (top, right, bottom, left). */
export function boxSides(value: string): [string, string, string, string] | undefined {
	const tokens = cssTokens(value);
	if (!tokens.length || tokens.length > 4) return undefined;
	const [top, right = top, bottom = top, left = right] = tokens as [string, ...string[]];
	return [top, right, bottom!, left!];
}
