// Background picture values of mail HTML: `background-repeat`, `background-size`,
// `background-position` and the same parts of the `background` shorthand. The picture itself is
// only named here; the printer draws `cid:` and `data:` pictures and never fetches one.

import { cssLength, cssTokens, type CssWidth } from './css-values';

export type BackgroundRepeat = 'repeat' | 'no-repeat' | 'repeat-x' | 'repeat-y';

/** `cover`, `contain`, or a width and height, each `undefined` for `auto`. */
export type BackgroundSize = 'cover' | 'contain' | [CssWidth | undefined, CssWidth | undefined];

/** A horizontal and vertical offset: a percentage aligns the picture's point with the box's. */
export type BackgroundPosition = [CssWidth, CssWidth];

export interface EmailBackgroundImage {
	/** A `cid:` or `data:` URL. */
	src: string;
	repeat: BackgroundRepeat;
	size?: BackgroundSize;
	position?: BackgroundPosition;
}

export interface BackgroundParts {
	repeat?: BackgroundRepeat;
	size?: BackgroundSize;
	position?: BackgroundPosition;
}

const KEYWORD_OFFSETS: Readonly<Record<string, number>> = {
	left: 0,
	top: 0,
	center: 50,
	right: 100,
	bottom: 100,
};

/** A position or size component: a percentage, or a length in points (negative allowed). */
function offset(token: string, size: number): CssWidth | undefined {
	const percent = /^(-?\d{1,4}(?:\.\d{0,4})?)%$/.exec(token);
	if (percent) return { percent: Number(percent[1]) };
	const points = cssLength(token, size);
	return points === undefined ? undefined : { pt: Math.max(-20_000, Math.min(points, 20_000)) };
}

export function cssBackgroundRepeat(value: string): BackgroundRepeat | undefined {
	const tokens = value.trim().toLowerCase().split(/\s+/);
	const [first, second = first] = tokens;
	if (first === 'repeat-x' || first === 'repeat-y') return first;
	if (first === 'no-repeat' && second === 'no-repeat') return 'no-repeat';
	if (first === 'repeat' && second === 'no-repeat') return 'repeat-x';
	if (first === 'no-repeat' && second === 'repeat') return 'repeat-y';
	if (first === 'repeat' || first === 'space' || first === 'round') return 'repeat';
	return undefined;
}

export function cssBackgroundSize(value: string, size: number): BackgroundSize | undefined {
	const tokens = cssTokens(value.trim().toLowerCase());
	if (tokens.length === 1 && (tokens[0] === 'cover' || tokens[0] === 'contain')) return tokens[0];
	if (!tokens.length || tokens.length > 2) return undefined;
	const parts = tokens.map((token) => (token === 'auto' ? undefined : offset(token, size)));
	if (parts.some((part, index) => !part && tokens[index] !== 'auto')) return undefined;
	if (parts.some((part) => part && ('pt' in part ? part.pt <= 0 : part.percent <= 0)))
		return undefined;
	return [parts[0], parts[1]];
}

export function cssBackgroundPosition(value: string, size: number): BackgroundPosition | undefined {
	const tokens = cssTokens(value.trim().toLowerCase());
	if (!tokens.length || tokens.length > 2) return undefined;
	let [first, second] = tokens as [string, string | undefined];
	// `top left` and `bottom` name the vertical offset first, or alone.
	if (first === 'top' || first === 'bottom') {
		if (second === undefined) return [{ percent: 50 }, { percent: KEYWORD_OFFSETS[first]! }];
		if (second === 'left' || second === 'right' || second === 'center')
			[first, second] = [second, first];
	}
	const read = (token: string | undefined) =>
		token === undefined
			? { percent: 50 }
			: KEYWORD_OFFSETS[token] !== undefined
				? { percent: KEYWORD_OFFSETS[token] }
				: offset(token, size);
	const x = read(first);
	const y = read(second);
	return x && y ? [x, y] : undefined;
}

const REPEATS = new Set(['repeat', 'no-repeat', 'repeat-x', 'repeat-y', 'space', 'round']);

/** The repeat, position and size of a `background` shorthand, its `url()` and colour removed. */
export function cssBackgroundParts(rest: string, size: number): BackgroundParts {
	const parts: BackgroundParts = {};
	const tokens = cssTokens(rest.toLowerCase().replace(/\//g, ' / '));
	const repeat: string[] = [];
	const position: string[] = [];
	const sizes: string[] = [];
	let afterSlash = false;
	for (const token of tokens) {
		if (token === '/') afterSlash = true;
		else if (REPEATS.has(token)) repeat.push(token);
		else if (afterSlash && sizes.length < 2 && /^(cover|contain|auto|-?[\d.])/.test(token))
			sizes.push(token);
		else if (KEYWORD_OFFSETS[token] !== undefined || /^-?[\d.]/.test(token)) {
			afterSlash = false;
			if (position.length < 2) position.push(token);
		}
	}
	const readRepeat = repeat.length ? cssBackgroundRepeat(repeat.slice(0, 2).join(' ')) : undefined;
	if (readRepeat) parts.repeat = readRepeat;
	const readPosition = position.length
		? cssBackgroundPosition(position.join(' '), size)
		: undefined;
	if (readPosition) parts.position = readPosition;
	const readSize = sizes.length ? cssBackgroundSize(sizes.join(' '), size) : undefined;
	if (readSize) parts.size = readSize;
	return parts;
}
