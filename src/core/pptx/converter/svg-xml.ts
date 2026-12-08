/** Escape the five XML-reserved characters. */
export function escapeSvgXml(s: string): string {
	return s
		.replace(/&/g, '&amp;')
		.replace(/</g, '&lt;')
		.replace(/>/g, '&gt;')
		.replace(/"/g, '&quot;')
		.replace(/'/g, '&apos;');
}

/** Encode values for a fixed set of trusted SVG attribute names at the render site. */
export function svgAttributes(map: Record<string, string | number | undefined>): string {
	let out = '';
	for (const [k, v] of Object.entries(map)) {
		if (v !== undefined && v !== '') {
			out += ` ${k}="${escapeSvgXml(String(v))}"`;
		}
	}
	return out;
}
