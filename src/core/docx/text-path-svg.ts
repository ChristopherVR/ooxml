// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Legacy WordArt as SVG: each line of the text stretched over its share of the shape's box. It is
// real text with a set length, so a view needs no glyph outlines and the PDF export keeps it as text.
import { appendSvg, type createSvg } from '../drawingml/svg-elements';
import { cssFontFamily } from '../text/css-font-family';
import type { TextMeasurer } from './layout/measure';
import type { ShapeTextPath } from './shape-model';

const round = (value: number) => Math.round(value * 100) / 100;

/** Share of the em box a Latin text face's letters take, where no font is measured. */
const CAPITALS = 0.72;
const SMALL_LETTERS = 0.52;
const DESCENT = 0.21;
/** The advance of an average letter, in ems, where no font is measured. */
const ADVANCE = 0.52;

/** How far a line's letters reach above and below the baseline, in ems. */
function inkOf(line: string): { above: number; below: number } {
	return {
		above: /[^\sacegm-suvwxyz.,;:_-]/u.test(line) ? CAPITALS : SMALL_LETTERS,
		below: /[gjpqyQ,;_]/u.test(line) ? DESCENT : 0,
	};
}

export interface TextPathPaint {
	fill: string;
	stroke: string;
	strokeWidthPx: number;
}

/** Draws the text of legacy WordArt over a box of `w` by `h` pixels. */
export function appendTextPath(
	parent: ReturnType<typeof createSvg>,
	path: ShapeTextPath,
	w: number,
	h: number,
	paint: TextPathPaint,
	measurer?: TextMeasurer,
): void {
	const family = path.fontFamily ?? 'Arial';
	const band = h / path.lines.length;
	const widths = path.lines.map((line) => {
		const font = { family, sizePx: 100, bold: !!path.bold, italic: !!path.italic };
		return measurer?.widthOf(line, font) ?? [...line].length * ADVANCE * 100;
	});
	const widest = Math.max(...widths);
	if (!(band > 0 && w > 0 && widest > 0)) return;
	path.lines.forEach((line, index) => {
		if (!line.trim()) return;
		// Without `trim` one em fills the height and its foot is the font's descent.
		const { above, below } = path.trim ? inkOf(line) : { above: 1 - DESCENT, below: DESCENT };
		const size = band / (above + below);
		const length = (w * widths[index]!) / widest;
		const slack = w - length;
		const x = path.align === 'left' ? 0 : path.align === 'right' ? slack : slack / 2;
		appendSvg(parent, 'text', {
			x: round(x),
			y: round(band * (index + 1) - below * size),
			'font-family': cssFontFamily(family),
			'font-size': round(size),
			...(path.bold && { 'font-weight': 700 }),
			...(path.italic && { 'font-style': 'italic' }),
			textLength: round(length),
			lengthAdjust: 'spacingAndGlyphs',
			fill: paint.fill,
			stroke: paint.stroke,
			'stroke-width': paint.strokeWidthPx,
		}).textContent = line;
	});
}
