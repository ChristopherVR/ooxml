import {
	buildFontFamilyString,
	getSubstituteFontFamily,
	getSubstituteFonts,
	hasDirectSubstitution,
	stripFontStyleSuffix,
} from 'ooxml-core/text';

/** Distinct families remembered; a drawing uses a handful, so this only bounds hostile input. */
const MAX_CACHED = 512;
const stacks = new Map<string, string>();
/** What Visio 16 draws a font with that is not installed, whatever the drawing's default font. */
const MISSING_FONT = 'Calibri';
/**
 * Families with substitutes of their own that Visio draws in Calibri as well where they are missing,
 * which is nearly everywhere: neither Windows nor Office installs them (measured in Visio 16). The substitutes stay for a reader who has neither
 * Calibri nor its clone.
 */
const NOT_INSTALLED = new Set([
	'helvetica neue',
	'palatino',
	'trebuchet',
	'bebas neue',
	'oswald',
	'source sans pro extralight',
	'franklin gothic',
	'aptos display',
]);

/**
 * The CSS `font-family` list text is painted and measured with: the drawing's family first, then
 * its metric-compatible substitutes (Calibri, then Carlito; Cambria, then Caladea) and a generic
 * family. A reader without the Office font gets the clone, installed or loaded by the webfont
 * fallback (`googleFonts`), so line breaks follow the saved metrics instead of the browser's
 * default face. Visio itself draws every font it does not find in Calibri, so a family that comes
 * with neither Windows nor Office falls back to that. Painting and the canvas measurer must use the
 * same list, or wrapping and the drawn glyphs disagree.
 */
export function visioFontStack(family: string): string {
	const cached = stacks.get(family);
	if (cached !== undefined) return cached;
	const stack = fontStack(family);
	if (stacks.size >= MAX_CACHED) stacks.clear();
	stacks.set(family, stack);
	return stack;
}

function fontStack(family: string): string {
	const listed = hasDirectSubstitution(family);
	const base = stripFontStyleSuffix(family);
	const known = (listed ? family : (base ?? family)).trim().toLowerCase();
	if (NOT_INSTALLED.has(known)) {
		const [clone] = getSubstituteFonts(MISSING_FONT);
		const own = base ? [base] : [];
		const calibri = [MISSING_FONT, ...(clone ? [clone] : [])];
		return buildFontFamilyString(family.trim(), [
			...own,
			...calibri,
			...getSubstituteFonts(family),
		]);
	}
	const substitutes = getSubstituteFontFamily(family);
	return listed
		? substitutes
		: substitutes.replace(/, sans-serif$/u, `, ${getSubstituteFontFamily(MISSING_FONT)}`);
}

/**
 * The renderer paints a drawing family as its substitute list; the PDF keeps choosing its
 * standard or supplied font by the drawing's own family, as before that list existed. Any other
 * list (a converted metafile's) is read as written.
 */
export function drawingFontFamily(value: string): string {
	const primary = primaryFontFamily(value);
	return visioFontStack(primary) === value ? primary : value;
}

/** The first family of a CSS `font-family` list, unquoted (the drawing's own family). */
export function primaryFontFamily(value: string): string {
	const trimmed = value.trim();
	const quote = trimmed[0];
	if (quote === '"' || quote === "'") {
		const end = trimmed.indexOf(quote, 1);
		return end < 0 ? trimmed.slice(1) : trimmed.slice(1, end);
	}
	return (trimmed.split(',')[0] ?? '').trim();
}
