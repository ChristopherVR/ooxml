/**
 * Gradient and colour text that goes into CSS as it stands: `PptxSlide.backgroundGradient`,
 * `ShapeStyle.fillGradient`, a table cell's `gradientFillCss`, a colour someone typed. The loader
 * writes this text itself, but the same field also arrives from a saved model or from another
 * person in a shared room, so a surface asks here before it paints with it.
 */

/** What gradients and colours are written with. None of these loads anything. */
const PAINT_FUNCTIONS: ReadonlySet<string> = new Set([
	'',
	'linear-gradient',
	'radial-gradient',
	'conic-gradient',
	'repeating-linear-gradient',
	'repeating-radial-gradient',
	'repeating-conic-gradient',
	'rgb',
	'rgba',
	'hsl',
	'hsla',
	'hwb',
	'lab',
	'lch',
	'oklab',
	'oklch',
	'color',
	'color-mix',
	'calc',
]);
const LONGEST_FUNCTION = 28;

/** Many times the longest gradient written here: some 900 stops, drawn once for each side. */
const MAX_LENGTH = 500_000;
/** Written here are at most three: a gradient, a colour in it, a sum in that. */
const MAX_NESTING = 32;

/**
 * A gradient CSS has no function for, drawn as an SVG and percent-encoded, its brackets too
 * (`cssDrawingUrl`). A browser draws an SVG background without loading anything it names.
 */
const DRAWN_GRADIENT = /url\("data:image\/svg\+xml,[\w%.!~*'-]*"\)/gu;
const PLAIN = /^[\w\s#%.,()+*/-]*$/u;
/** Most colours are one word, which needs no closer look. */
const ONE_WORD = /^#?[\da-z]{1,40}$/iu;

/** Whether every bracket closes and belongs to a function in {@link PAINT_FUNCTIONS}. */
function onlyPaintFunctions(text: string): boolean {
	let depth = 0;
	for (let at = 0; at < text.length; at++) {
		const code = text.charCodeAt(at);
		if (code === 41 && --depth < 0) return false;
		if (code !== 40) continue;
		if (++depth > MAX_NESTING) return false;
		const name = /[\w-]*$/u.exec(text.slice(Math.max(0, at - LONGEST_FUNCTION), at))![0];
		if (!PAINT_FUNCTIONS.has(name.toLowerCase())) return false;
	}
	return depth === 0;
}

/**
 * `value` when it is nothing but colours and gradients, as a `background`, a `background-image` or
 * a colour takes them; otherwise `undefined`. What it lets through names no address, ends no
 * declaration and stays inside the function it is placed in.
 */
export function cssPaint(value: unknown): string | undefined {
	if (typeof value !== 'string' || value === '' || value.length > MAX_LENGTH) return undefined;
	if (ONE_WORD.test(value)) return value;
	const text = value.replace(DRAWN_GRADIENT, ' ');
	return PLAIN.test(text) && !text.includes('/*') && onlyPaintFunctions(text) ? value : undefined;
}

/** A gradient, pattern or the like of the same document. */
const OWN_PAINT = /^url\(#[^\s"'()\\<>]{1,500}\)$/u;
/** A theme token, on its own or with the colour that stands in for it. */
const TOKEN = /^var\(--[\w-]{1,100}(?:,([^()]{1,100}))?\)$/u;

/**
 * `value` when an SVG `fill` or `stroke` may take it: a colour, a theme token, or a paint of the
 * same document (`url(#id)`); otherwise `undefined`. A paint of another document would be loaded.
 */
export function svgPaint(value: unknown): string | undefined {
	if (typeof value !== 'string') return undefined;
	if (OWN_PAINT.test(value)) return value;
	const token = TOKEN.exec(value);
	if (token) return token[1] === undefined || cssPaint(token[1]) ? value : undefined;
	return value.includes('url(') ? undefined : cssPaint(value);
}
