/**
 * Equation markup, in the parser's object form, reduced to a formula: math, the text of its runs
 * and how they look. For markup someone else sent (a collaborator) or that comes from another part
 * (a paste), which is written into a document as it is and must not bring a link that acts or name
 * a part of the package.
 *
 * `docx/equation-content` answers the same for WordprocessingML, where a formula can hold more.
 *
 * @module math/plain-equation
 */

const names = (list: string): ReadonlySet<string> => new Set(list.split(' '));

/** What the prefixes below have to mean where the markup declares them itself. */
const NAMESPACES: Readonly<Record<string, readonly string[]>> = {
	m: [
		'http://schemas.openxmlformats.org/officeDocument/2006/math',
		'http://purl.oclc.org/ooxml/officeDocument/math',
	],
	a: [
		'http://schemas.openxmlformats.org/drawingml/2006/main',
		'http://purl.oclc.org/ooxml/drawingml/main',
	],
	a14: ['http://schemas.microsoft.com/office/drawing/2010/main'],
	mc: ['http://schemas.openxmlformats.org/markup-compatibility/2006'],
};

/**
 * The look of a run (ECMA-376 Part 1, 21.1.2.3.9) and what its fills, lines and effects hold.
 * Without links, sounds, pictures and extensions: those act, or name another part.
 */
const DRAWING = names(
	'ln noFill solidFill gradFill pattFill grpFill effectLst highlight uLnTx uLn uFillTx uFill ' +
		'latin ea cs sym rtl gsLst gs lin path fillToRect tileRect fgClr bgClr prstDash custDash ds ' +
		'round bevel miter headEnd tailEnd blur glow innerShdw outerShdw prstShdw reflection softEdge ' +
		'srgbClr schemeClr sysClr prstClr hslClr scrgbClr tint shade comp inv gray alpha alphaOff ' +
		'alphaMod hue hueOff hueMod sat satOff satMod lum lumOff lumMod red redOff redMod green ' +
		'greenOff greenMod blue blueOff blueMod gamma invGamma',
);
/** One whole name; the reader marks repeated siblings with their place (`m:r#pptx-order-3`). */
const NAME = /^(?:[A-Za-z_][\w.-]*:)?[A-Za-z_][\w.-]*$/;
const PLACE_MARK = /#pptx-order-\d+$/;

type Place = 'formula' | 'choice' | 'fallback' | 'drawing' | 'leaf';

/** The place inside the element `key` found in `place`; `undefined` when it does not belong there. */
function inside(key: string, place: Place): Place | undefined {
	const tag = key.replace(PLACE_MARK, '');
	if (!NAME.test(tag)) return undefined;
	const colon = tag.indexOf(':');
	const [prefix, name] = [tag.slice(0, Math.max(colon, 0)), tag.slice(colon + 1)];
	switch (place) {
		case 'formula':
			if (prefix === 'm' || tag === 'a14:m') return 'formula';
			if (tag === 'mc:AlternateContent') return 'choice';
			return tag === 'a:rPr' ? 'drawing' : undefined;
		case 'choice':
			if (tag === 'mc:Choice') return 'formula';
			return tag === 'mc:Fallback' ? 'fallback' : undefined;
		case 'fallback':
			if (tag === 'a:rPr') return 'drawing';
			return tag === 'a:r' ? 'fallback' : tag === 'a:t' ? 'leaf' : undefined;
		case 'drawing':
			return prefix === 'a' && DRAWING.has(name) ? 'drawing' : undefined;
		default:
			return undefined;
	}
}

/** Whether an attribute means the same in any document: none that names a relationship. */
function ownAttribute(name: string, value: unknown): boolean {
	if (typeof value === 'object' || !NAME.test(name)) return false;
	const colon = name.indexOf(':');
	if (colon < 0) return true;
	const prefix = name.slice(0, colon);
	if (prefix === 'xmlns') {
		const local = name.slice(colon + 1);
		return !Object.hasOwn(NAMESPACES, local) || NAMESPACES[local]!.includes(String(value));
	}
	return prefix === 'xml' || prefix === 'm';
}

/** Deeper than any equation; more is not one. */
const MAX_DEPTH = 256;

type Fields = Record<string, unknown>;

/** Whether a value that does not belong in an equation may stay, asked with its key. */
export type KeepForeign = (key: string, value: unknown) => boolean;

/**
 * `markup` without what does not belong in an equation, and without what `keep` does not vouch for
 * (what a file had in its own equations). The same object when nothing had to go; `undefined` when
 * it is no equation at all.
 */
export function plainEquation(markup: unknown, keep: KeepForeign = () => false): unknown {
	const reduce = (node: unknown, place: Place, depth: number): unknown => {
		if (typeof node !== 'object' || node === null) return node;
		if (depth > MAX_DEPTH) return undefined;
		if (Array.isArray(node)) {
			const items = node.map((item) => reduce(item, place, depth + 1));
			return items.every((item, index) => item === node[index])
				? node
				: items.filter((item) => item !== undefined);
		}
		const kept: Fields = {};
		let changed = false;
		for (const [key, value] of Object.entries(node)) {
			let next: unknown;
			if (key.startsWith('@_')) {
				next = ownAttribute(key.slice(2), value) || keep(key, value) ? value : undefined;
			} else if (key === '#text') {
				next = typeof value === 'object' ? undefined : value;
			} else {
				const child = inside(key, place);
				if (child) next = reduce(value, child, depth + 1);
				else next = keep(key, value) ? value : undefined;
			}
			changed ||= next !== value;
			if (next !== undefined) kept[key] = next;
		}
		return changed ? kept : node;
	};
	if (typeof markup !== 'object' || markup === null || Array.isArray(markup)) return undefined;
	const equation = reduce(markup, 'formula', 0) as Fields;
	return Object.keys(equation).some((key) => !key.startsWith('@_') && key !== '#text')
		? equation
		: undefined;
}

/** Whether `markup` is an equation and nothing else. */
export const isPlainEquation = (markup: unknown): boolean =>
	markup !== undefined && plainEquation(markup) === markup;
