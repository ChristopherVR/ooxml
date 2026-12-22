/**
 * Whether WordArt read from a file looks as this editor would draw and write it. A gradient of more
 * than two plain colours is mostly Word's or Excel's own WordArt, in any font and with effects this
 * editor would replace; taking it as editable WordArt would show and save it as something else. The
 * callers leave such text alone, with its source markup.
 */
import { NS, elements, first, type XmlElement } from '../xml/index';
import { WORD_ART_OUTLINE_EMU, WORD_ART_SHADOW } from './word-art';

const reader =
	(namespace: string) =>
	(node: XmlElement | undefined, name: string): string | undefined =>
		(namespace === NS.a ? node?.getAttribute(name) : node?.getAttributeNS(namespace, name)) ||
		undefined;

/** Whether `parent` holds one plain sRGB colour, with at most an opacity when `alpha` is set. */
function plainColor(parent: XmlElement | undefined, namespace: string, alpha = false): boolean {
	const [color, ...more] = parent ? elements(parent) : [];
	return (
		!more.length &&
		color?.localName === 'srgbClr' &&
		color.namespaceURI === namespace &&
		elements(color).every((node) => alpha && node.localName === 'alpha')
	);
}

const OUTLINE_PARTS = new Set(['solidFill', 'noFill', 'prstDash', 'round', 'bevel', 'miter']);

/** No outline, or a solid one in a plain colour and the width written here. */
export function isOwnWordArtOutline(line: XmlElement | undefined, namespace: string): boolean {
	if (!line || first(line, 'noFill', namespace)) return true;
	const attr = reader(namespace);
	return (
		attr(line, 'w') === String(WORD_ART_OUTLINE_EMU) &&
		(attr(line, 'cmpd') ?? 'sng') === 'sng' &&
		elements(line).every((node) => OUTLINE_PARTS.has(node.localName)) &&
		plainColor(first(line, 'solidFill', namespace), namespace) &&
		(attr(first(line, 'prstDash', namespace), 'val') ?? 'solid') === 'solid'
	);
}

/** No shadow, or the one written here, whatever its colour. */
export function isOwnWordArtShadow(shadow: XmlElement | undefined, namespace: string): boolean {
	if (!shadow) return true;
	const attr = reader(namespace);
	const number = (name: string, usual: number) => Number(attr(shadow, name) ?? usual);
	const { blurRad, dist, dir, opacity } = WORD_ART_SHADOW;
	const color = first(shadow, 'srgbClr', namespace);
	return (
		number('blurRad', 0) === blurRad &&
		number('dist', 0) === dist &&
		number('dir', 0) === dir &&
		number('sx', 100000) === 100000 &&
		number('sy', 100000) === 100000 &&
		number('kx', 0) === 0 &&
		number('ky', 0) === 0 &&
		plainColor(shadow, namespace, true) &&
		Number(attr(first(color, 'alpha', namespace), 'val')) === opacity
	);
}

/** No glow, or one in a plain colour. */
export const isOwnWordArtGlow = (glow: XmlElement | undefined, namespace: string): boolean =>
	!glow || plainColor(glow, namespace, true);
