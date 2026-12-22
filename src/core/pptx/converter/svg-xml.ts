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

/**
 * Paint and address attributes that would make a reader fetch something. A slide's own SVG only
 * points inside the file, so any other target is a value from the deck and is left out.
 */
const REFERENCES = new Set([
	'fill',
	'stroke',
	'color',
	'filter',
	'clip-path',
	'marker-start',
	'marker-end',
]);
const isOutsideReference = (name: string, value: string) =>
	REFERENCES.has(name) && /url\s*\(/iu.test(value) && !/^url\(#[\w-]+\)$/u.test(value);

/** Encode values for a fixed set of trusted SVG attribute names at the render site. */
export function svgAttributes(map: Record<string, string | number | undefined>): string {
	let out = '';
	for (const [k, v] of Object.entries(map)) {
		if (v !== undefined && v !== '' && !isOutsideReference(k, String(v))) {
			out += ` ${k}="${escapeSvgXml(String(v))}"`;
		}
	}
	return out;
}
