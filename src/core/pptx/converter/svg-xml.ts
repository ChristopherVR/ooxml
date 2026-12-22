// Characters XML 1.0 has no way to write: one of them makes the whole file unreadable.
// oxlint-disable-next-line no-control-regex
const ILLEGAL = /[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]|\p{Surrogate}/gu;

/** Markup or text without the characters XML cannot hold. */
export const withoutIllegalXml = (text: string) => text.replace(ILLEGAL, '');

/** Escape the five XML-reserved characters and leave out what XML cannot hold. */
export function escapeSvgXml(s: string): string {
	return withoutIllegalXml(s)
		.replace(/&/g, '&amp;')
		.replace(/</g, '&lt;')
		.replace(/>/g, '&gt;')
		.replace(/"/g, '&quot;')
		.replace(/'/g, '&apos;');
}

const OWN_REFERENCE = /^url\(#[\w-]+\)$/u;
const COLOR = /^(?:#[\da-f]{3,8}|[a-z]+|(?:rgb|hsl)a?\([\d\s.,%/+-]*\))$/iu;

/** Attributes that take a colour or one of the file's own gradients and patterns. */
const PAINTS = new Set(['fill', 'stroke', 'color', 'stop-color', 'flood-color', 'lighting-color']);
/** Attributes that only point at the file's own definitions. */
const REFERENCES = new Set([
	'filter',
	'clip-path',
	'mask',
	'marker-start',
	'marker-mid',
	'marker-end',
]);
/** Attributes whose value is made of numbers. */
const NUMBERS =
	/^(?:d|points|transform|gradientTransform|viewBox|[cfr]?[xyr]|[xy][12]|d[xy]|ref[XY]|width|height|rx|ry|offset|textLength|font-size|marker(?:Width|Height)|stroke-(?:width|dasharray)|stdDeviation|(?:[a-z]+-)?opacity)$/u;

/**
 * Whether the attribute may hold the value. A paint is a colour or the file's own `url(#id)`, by
 * an allow-list, since CSS can hide an address from a deny-list (`\75rl(`). A number that could
 * not be worked out is no value either.
 */
function isSafeValue(name: string, value: string): boolean {
	if (PAINTS.has(name)) return COLOR.test(value) || OWN_REFERENCE.test(value);
	if (REFERENCES.has(name)) return OWN_REFERENCE.test(value);
	return !NUMBERS.test(name) || !/NaN|Infinity|undefined/u.test(value);
}

/**
 * A refused value is left out, except the fill of a shape: SVG paints a missing one black. Text
 * without a fill stays readable, in black or the colour of the text around it.
 */
const refused = (name: string, text: boolean) => (name === 'fill' && !text ? ' fill="none"' : '');

/** Encode values for a fixed set of trusted SVG attribute names at the render site. */
export function svgAttributes(
	map: Record<string, string | number | undefined>,
	/** The attributes are those of a `text` or `tspan`. */
	text = false,
): string {
	let out = '';
	for (const [k, v] of Object.entries(map)) {
		if (v !== undefined && v !== '')
			out += isSafeValue(k, String(v)) ? ` ${k}="${escapeSvgXml(String(v))}"` : refused(k, text);
	}
	return out;
}

/**
 * Markup whose attributes were written out by a painter of its own, without the values
 * {@link svgAttributes} would have refused. The values are expected to be escaped already.
 */
export function withSafeSvgValues(markup: string): string {
	let text = false;
	return markup.replace(
		/<([a-z]+)| ([\w-]+)="([^"<>]*)"/giu,
		(match, tag: string | undefined, name: string, value: string) => {
			if (!tag) return isSafeValue(name, value) ? match : refused(name, text);
			text = tag === 'text' || tag === 'tspan';
			return match;
		},
	);
}
