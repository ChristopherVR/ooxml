// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Legacy WordArt: a VML shape with a `v:textpath` draws its `string` in place of its outline. With
// `fitshape` the text is stretched to the shape's box, which for a shape whose text paths are the
// box's own top and bottom (Word's plain text, shape type 136) needs no bending. Every other text
// path (arches, waves, slants, text along a line) is not drawn, and neither are its bare guides.
import type { DrawingPath } from '../drawingml/types';
import { parseCssDeclarations } from '../text/css-values';
import { first } from '../xml/index';
import type { ShapeTextPath } from './shape-model';
import { VML_NS } from './vml-placement';
import type { XmlElement } from './xml';

/** More text than any WordArt holds; a longer one stays a placeholder. */
export const MAX_TEXT_PATH_CHARS = 4096;
const MAX_TEXT_PATH_LINES = 64;

const on = (value: string | undefined): boolean => /^(?:t|true|1)$/i.test(value ?? '');

/** Whether the paths are the box's top edge and then its bottom edge, each read left to right. */
function spansBox(paths: readonly DrawingPath[] | undefined): boolean {
	const lines: { x: number; y: number }[][] = [];
	for (const path of paths ?? []) {
		if (!(path.width && path.height)) return false;
		for (const command of path.commands) {
			if (command.op !== 'M' && command.op !== 'L') return false;
			const point = { x: command.x / path.width, y: command.y / path.height };
			if (command.op === 'M') lines.push([point]);
			else lines.at(-1)?.push(point);
		}
	}
	const near = (a: number, b: number) => Math.abs(a - b) < 0.001;
	return (
		lines.length === 2 &&
		lines.every(
			([from, to, more], side) =>
				from &&
				to &&
				!more &&
				near(from.x, 0) &&
				near(to.x, 1) &&
				near(from.y, side) &&
				near(to.y, side),
		)
	);
}

/** The font family of a text path's style: its `font-family`, without the quotes. */
const familyOf = (value: string | undefined): string | undefined =>
	value?.split(',', 1)[0]?.replace(/["']/gu, '').trim().slice(0, 256) || undefined;

/**
 * The WordArt of a shape, `null` when it is WordArt that cannot be drawn, or undefined when the
 * shape is no WordArt. The shape's own `v:textpath` comes before its type's, attribute by attribute.
 */
export function vmlTextPath(
	shape: XmlElement,
	base: XmlElement | undefined,
	paths: readonly DrawingPath[] | undefined,
): ShapeTextPath | null | undefined {
	const own = first(shape, 'textpath', VML_NS);
	const inherited = first(base, 'textpath', VML_NS);
	const read = (name: string) =>
		own?.getAttribute(name) ?? inherited?.getAttribute(name) ?? undefined;
	const text = read('string');
	if (!text || !on(read('on'))) return undefined;
	if (!on(read('fitshape')) || on(read('xscale')) || text.length > MAX_TEXT_PATH_CHARS) return null;
	const lines = text.split(/\r\n?|\n/u);
	if (lines.length > MAX_TEXT_PATH_LINES || !text.trim() || !spansBox(paths)) return null;
	const style = parseCssDeclarations(read('style') ?? '');
	if (on(style.get('v-rotate-letters')) || on(style.get('v-same-letter-heights'))) return null;
	const family = familyOf(style.get('font-family'));
	const align = style.get('v-text-align')?.toLowerCase();
	return {
		lines,
		...(family && { fontFamily: family }),
		...(/^(?:bold|bolder|[6-9]00)$/i.test(style.get('font-weight') ?? '') && {
			bold: true as const,
		}),
		...(/^(?:italic|oblique)$/i.test(style.get('font-style') ?? '') && { italic: true as const }),
		...((align === 'left' || align === 'right') && { align }),
		...(on(read('trim')) && { trim: true as const }),
	};
}
