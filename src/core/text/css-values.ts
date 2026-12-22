/**
 * The CSS declarations and colours of clipboard HTML and VML `style` attributes. Apart from the
 * HTML lexer (`html-tokens.ts`), so a reader of VML styles does not load it.
 */

/** A `style` attribute's declarations, property names lower-cased. */
export function parseCssDeclarations(text: string): Map<string, string> {
	const out = new Map<string, string>();
	for (const decl of text.split(';')) {
		const colon = decl.indexOf(':');
		if (colon < 0) continue;
		out.set(
			decl.slice(0, colon).trim().toLowerCase(),
			decl
				.slice(colon + 1)
				.replace(/!important/gi, '')
				.trim(),
		);
	}
	return out;
}

const NAMED_COLORS: Record<string, string> = {
	black: '000000',
	white: 'FFFFFF',
	red: 'FF0000',
	green: '008000',
	lime: '00FF00',
	blue: '0000FF',
	yellow: 'FFFF00',
	orange: 'FFA500',
	purple: '800080',
	gray: '808080',
	grey: '808080',
	silver: 'C0C0C0',
	navy: '000080',
	maroon: '800000',
	teal: '008080',
	olive: '808000',
	aqua: '00FFFF',
	cyan: '00FFFF',
	fuchsia: 'FF00FF',
	magenta: 'FF00FF',
	darkblue: '00008B',
	darkred: '8B0000',
	darkgreen: '006400',
	darkcyan: '008B8B',
	darkmagenta: '8B008B',
	darkgray: 'A9A9A9',
	darkgrey: 'A9A9A9',
	lightgray: 'D3D3D3',
	lightgrey: 'D3D3D3',
	darkyellow: '808000',
};

/** A CSS colour (`#rgb`, `#rrggbb`, `rgb()`, a basic name) as upper-case `RRGGBB`. */
export function parseCssColorHex(text: string): string | undefined {
	const value = text.trim().toLowerCase();
	const hex = /^#([0-9a-f]{3}|[0-9a-f]{6})$/.exec(value)?.[1];
	if (hex) return (hex.length === 3 ? [...hex].map((ch) => ch + ch).join('') : hex).toUpperCase();
	const rgb = /^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)(?:\s*,\s*([\d.]+))?/.exec(value);
	if (rgb) {
		// A fully transparent colour paints nothing (browsers copy `rgba(0, 0, 0, 0)` backgrounds).
		if (rgb[4] !== undefined && Number(rgb[4]) === 0) return undefined;
		return rgb
			.slice(1, 4)
			.map((n) => Math.min(255, Number(n)).toString(16).padStart(2, '0'))
			.join('')
			.toUpperCase();
	}
	// Own names only, so `color:constructor` is an unknown colour.
	return Object.hasOwn(NAMED_COLORS, value) ? NAMED_COLORS[value] : undefined;
}
