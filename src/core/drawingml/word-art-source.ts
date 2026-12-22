/**
 * Whether WordArt read from a file looks as this editor would draw and write it. A gradient of more
 * than two plain colours is mostly Word's or Excel's own WordArt, in any font and with effects this
 * editor would replace; taking it as editable WordArt would show and save it as something else. The
 * callers leave such text alone, with its source markup.
 */
import { first, type XmlElement } from '../xml/index';
import { WORD_ART_OUTLINE_EMU, WORD_ART_SHADOW } from './word-art';
import { wordArtAttribute } from './word-art-gradient';

type Values = Readonly<Record<string, string | number>>;

/**
 * Whether `node` holds a plain colour, has these attributes, no other value for the `optional` ones, and inside it only
 * elements of these `names`. A dash is solid, and a colour change other than opacity has no name.
 */
function holds(
	node: XmlElement,
	namespace: string,
	names: string,
	required: Values = {},
	optional: Values = {},
): boolean {
	const attr = wordArtAttribute(namespace);
	const inside = Array.from(node.getElementsByTagNameNS('*', '*')) as XmlElement[];
	return (
		Object.entries(required).every(([name, value]) => attr(node, name) === String(value)) &&
		Object.entries(optional).every(
			([name, value]) => (attr(node, name) ?? String(value)) === String(value),
		) &&
		inside.some((child) => child.localName === 'srgbClr') &&
		inside.every(
			(child) =>
				names.split(' ').includes(child.localName) &&
				(child.localName !== 'prstDash' || attr(child, 'val') === 'solid'),
		)
	);
}

/** No outline, or a solid one in a plain colour and the width written here. */
export const isOwnWordArtOutline = (line: XmlElement | undefined, namespace: string): boolean =>
	!line ||
	Boolean(first(line, 'noFill', namespace)) ||
	holds(
		line,
		namespace,
		'solidFill srgbClr prstDash round bevel miter',
		{ w: WORD_ART_OUTLINE_EMU },
		{ cmpd: 'sng' },
	);

/** No shadow, or the one written here, whatever its colour. */
export function isOwnWordArtShadow(shadow: XmlElement | undefined, namespace: string): boolean {
	if (!shadow) return true;
	const { opacity, ...place } = WORD_ART_SHADOW;
	const alpha = first(first(shadow, 'srgbClr', namespace), 'alpha', namespace);
	const plain = { sx: 100000, sy: 100000, kx: 0, ky: 0 };
	return (
		holds(shadow, namespace, 'srgbClr alpha', place, plain) &&
		wordArtAttribute(namespace)(alpha, 'val') === String(opacity)
	);
}

/** No glow, or one in a plain colour. */
export const isOwnWordArtGlow = (glow: XmlElement | undefined, namespace: string): boolean =>
	!glow || holds(glow, namespace, 'srgbClr alpha');
