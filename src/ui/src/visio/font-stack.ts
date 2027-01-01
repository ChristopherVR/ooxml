import {
	buildFontFamilyString,
	getSubstituteFontFamily,
	getSubstituteFonts,
	hasDirectSubstitution,
	stripFontStyleSuffix,
} from 'ooxml-core/text';
import { isHostFontFamily, onFontSetChange } from '../fonts/font-set-events';
import { isFontFamilyInstalledLocally } from '../fonts/webfonts-browser';
import { namedFace, useNamedFace, useStandIn } from './named-faces';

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
	'aptos serif',
	'aptos mono',
]);
/**
 * Old names Visio finds no font for, so that it draws them in Calibri too, but which a browser on
 * Windows takes for Arial, Times New Roman, Courier New and others before it reads the rest of the list.
 * They come after Calibri and its clone, unless the host supplies the font.
 */
const ALIASED = new Set(['helvetica', 'times', 'courier', 'ms sans serif', 'ms serif']);
const isAliased = (family: string): boolean =>
	ALIASED.has(family.trim().toLowerCase()) && !isHostFontFamily(family.trim());
/**
 * Whether the browser has a font, by its name or as the face of ours that names it. Forgotten when a
 * face loads or the host's fonts change; listening from the start, this hears that before an editor
 * that paints again.
 */
const installed = new Map<string, boolean>();
if (typeof document !== 'undefined') onFontSetChange(document.fonts, () => installed.clear());
function isInstalled(family: string): boolean {
	let known = installed.get(family);
	if (known === undefined) {
		const face = namedFace(family)?.family;
		known =
			isFontFamilyInstalledLocally(family.trim()) || (!!face && isFontFamilyInstalledLocally(face));
		if (installed.size >= MAX_CACHED) installed.clear();
		installed.set(family, known);
	}
	return known;
}
/**
 * Free copies of a font with the same widths, which need no other stand-in in front of them. The list
 * of a light or semibold Segoe UI has that font itself before its copy.
 */
const COPIES =
	'"(?:Carlito|Caladea|Gelasio|Liberation Sans Narrow|Selawik)"|(?:"Segoe UI", )?"Selawik (?:Light|Semibold)"';
const LEADING = new RegExp(
	`^(?:"[^"]+ \\(face\\)", )?("[^"]+")(?:, "[^"]+ \\(face\\)")?(?:, (?:${COPIES}))?`,
	'u',
);
/** The list with a common font in the right width behind the drawing's own font and behind Calibri. */
function withStandIns(stack: string, family: string): string {
	const own = useStandIn(family);
	const listed = own ? stack.replace(LEADING, (leading) => `${leading}, "${own}"`) : stack;
	const calibri = listed.includes('"Carlito"') && useStandIn(MISSING_FONT);
	return !calibri || listed.includes(`"${calibri}"`)
		? listed
		: listed.replace('"Carlito"', `"Carlito", "${calibri}"`);
}
const calibriStack = (): string[] => [
	MISSING_FONT,
	...getSubstituteFonts(MISSING_FONT).slice(0, 1),
];

/**
 * The CSS `font-family` list text is painted and measured with: the drawing's family first, then
 * its metric-compatible substitutes (Calibri, then Carlito; Cambria, then Caladea) and a generic
 * family. A reader without the Office font gets the clone, installed or loaded by the webfont
 * fallback (`googleFonts`), so line breaks follow the saved metrics instead of the browser's
 * default face. Visio itself draws every font it does not find in Calibri, so a family that comes
 * with neither Windows nor Office falls back to that, after the other font the text names
 * (`fallback`), if it does. That other font is only for a family that is missing: where it is there,
 * Visio takes the letters it lacks from Calibri. Painting and the canvas measurer must use the
 * same list, or wrapping and the drawn glyphs disagree.
 */
export function visioFontStack(family: string, fallback?: string): string {
	const stack = ownStack(family);
	if (!fallback) return stack;
	const both = stackWith(family, fallback);
	return both === stack || isInstalled(family) ? stack : both;
}

/** The list for a `family` that is missing. It does not ask, so a painted list can be read back later. */
function stackWith(family: string, fallback: string): string {
	const stack = ownStack(family);
	const calibri = `"${MISSING_FONT}"`;
	// Only a list that ends in Calibri behind the family is one of a font that may be missing.
	if (isAliased(family) || !stack.includes(calibri, 1)) return stack;
	const copies = hasDirectSubstitution(fallback)
		? getSubstituteFonts(fallback).filter((name) => !/^(?:sans-)?serif$|^monospace$/u.test(name))
		: [];
	const second = buildFontFamilyString(fallback, copies);
	return stack.replace(calibri, (first) => `${second}, ${first}`);
}

function ownStack(family: string): string {
	if (isAliased(family)) {
		const [first, ...others] = calibriStack();
		return withStandIns(
			buildFontFamilyString(first!, [...others, family.trim(), ...getSubstituteFonts(family)]),
			family,
		);
	}
	const cached = stacks.get(family);
	if (cached !== undefined) return cached;
	const face = useNamedFace(family);
	const listed = fontStack(family);
	const stack = withStandIns(
		face
			? listed.replace(/^"[^"]*"/u, (own) =>
					face.first ? `"${face.family}", ${own}` : `${own}, "${face.family}"`,
				)
			: listed,
		family,
	);
	if (stacks.size >= MAX_CACHED) stacks.clear();
	stacks.set(family, stack);
	return stack;
}

function fontStack(family: string): string {
	const listed = hasDirectSubstitution(family);
	const base = stripFontStyleSuffix(family);
	const known = (listed ? family : (base ?? family)).trim().toLowerCase();
	if (NOT_INSTALLED.has(known)) {
		return buildFontFamilyString(family.trim(), [
			...(base ? [base] : []),
			...calibriStack(),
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
	const own = namedFontFamily(value);
	return visioFontStack(own) === value || fallbackOf(value) ? own : value;
}

/** The other font a painted list was made with. */
function fallbackOf(value: string): string | undefined {
	const own = namedFontFamily(value);
	const names = [...value.matchAll(/"([^"]+)"/gu)].map(([, name]) => name!);
	return ownStack(own) === value ? undefined : names.find((name) => stackWith(own, name) === value);
}

/** The family a painted list was made for (`visioFontStack`), which is not always its first one. */
export function namedFontFamily(value: string): string {
	const third = /^"Calibri", "[^"]+", (?:"Calibri \(like\)", )?"([^"]+)"/u.exec(value)?.[1];
	return third && isAliased(third) ? third : primaryFontFamily(value);
}

/**
 * The family text goes by in a PDF with these `fonts`: the drawing's own where one of them is named so,
 * else the other font the text names, or Calibri (or its clone), for one that Visio draws in Calibri
 * where it is missing.
 */
export function pdfFontFamily(value: string, fonts: { has(family: string): boolean }): string {
	const family = drawingFontFamily(value);
	if (family === value || fonts.has(family) || !missingFontFamily(family)) return family;
	return (
		[fallbackOf(value), ...calibriStack()].find((name) => name && fonts.has(name)) ?? MISSING_FONT
	);
}

/** Calibri for a font that is drawn in it where it is missing, as in Visio. */
export function missingFontFamily(family: string): string | undefined {
	return visioFontStack(family).includes(`"${MISSING_FONT}"`) ? MISSING_FONT : undefined;
}

/** Whether a font of that name is drawn in Calibri even where the browser says it has one. */
export { isAliased as isWindowsFontAlias };

/**
 * How much of an exported file the list for a run takes, in characters of up to six bytes, as the
 * estimate of its size counts them. Most are one byte, and a list can hold a dozen names.
 */
export function fontStackLength(family: string, fallback?: string): number {
	const written = visioFontStack(family, fallback).replace(/[&<>"']/gu, '&quot;');
	return Math.ceil(new TextEncoder().encode(written).length / 6);
}

/** The first family of a CSS `font-family` list, unquoted (the drawing's own family). */
export function primaryFontFamily(value: string): string {
	const trimmed = value.trim().replace(/^"[^"]+ \(face\)", /u, '');
	const quote = trimmed[0];
	if (quote === '"' || quote === "'") {
		const end = trimmed.indexOf(quote, 1);
		return end < 0 ? trimmed.slice(1) : trimmed.slice(1, end);
	}
	return (trimmed.split(',')[0] ?? '').trim();
}
