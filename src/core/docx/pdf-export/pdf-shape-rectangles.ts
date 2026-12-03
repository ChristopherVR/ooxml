import {
	paintPdfPath,
	type PdfPathPaintOptions,
	type PdfPathRect,
} from '../../pdf/write/pdf-drawing';
import type { PathStroke } from '../../pdf/write/pdf-scene-model';
import { childElements } from '../../pdf/write/pdf-svg-dom';
import { parseColor, parseTransform, type Rgba } from '../../pdf/write/pdf-svg-style';
import type { PdfVectorPage } from '../../pdf/write/pdf-vector';
import { signedTwipsFromPixels, twipsToPixels } from '../../units/index';
import { wordShapeExtentPx } from '../drawing-units';
import { wordPdfCoordinatePt } from './pdf-units';

export interface ShapeRectangle {
	x: number;
	y: number;
	width: number;
	height: number;
	fill?: Rgba;
	stroke?: PathStroke;
}

const RECTANGLE_ATTRIBUTES = new Set([
	'width',
	'height',
	'fill',
	'stroke',
	'stroke-width',
	'stroke-linejoin',
]);
const GROUP_ATTRIBUTES = new Set(['transform', 'data-word-translation']);
const RECTANGLE_PATH_ATTRIBUTES = new Set([...RECTANGLE_ATTRIBUTES, 'd', 'data-word-rectangle']);
const PT_PER_PX = 0.75;

/** Reads flat, solid preset rectangles and their group translations from the shape SVG. */
export function readShapeRectangles(svg: Element): ShapeRectangle[] | undefined {
	const rectangles: ShapeRectangle[] = [];
	const standalone = svg.getAttribute('aria-label') === 'rect';
	const stack = childElements(svg)
		.reverse()
		.map((element) => ({ element, x: 0, y: 0 }));
	while (stack.length) {
		const { element, x, y } = stack.pop()!;
		if (element.localName === 'g') {
			if (Array.from(element.attributes).some(({ name }) => !GROUP_ATTRIBUTES.has(name))) return;
			const transforms = parseTransform(
				element.getAttribute('data-word-translation') || element.getAttribute('transform'),
			);
			let left = x;
			let top = y;
			for (const [a, b, c, d, e, f] of transforms) {
				if (a !== 1 || b || c || d !== 1) return;
				left += e;
				top += f;
			}
			for (const node of childElements(element).reverse())
				stack.push({ element: node, x: left, y: top });
			continue;
		}
		const extent = standalone ? element.getAttribute('data-word-rectangle')?.split(' ') : undefined;
		const attributes = standalone ? RECTANGLE_PATH_ATTRIBUTES : RECTANGLE_ATTRIBUTES;
		if (element.localName !== (standalone ? 'path' : 'rect')) return;
		if (Array.from(element.attributes).some(({ name }) => !attributes.has(name))) return;
		// Word evaluates standalone geometry at whole twips and group geometry at the scaled size.
		const width = standalone
			? wordShapeExtentPx(Number(extent?.[0]))
			: Number(element.getAttribute('width'));
		const height = standalone
			? wordShapeExtentPx(Number(extent?.[1]))
			: Number(element.getAttribute('height'));
		const strokeWidth = Number(element.getAttribute('stroke-width'));
		if (![x, y, width, height, strokeWidth].every(Number.isFinite) || width <= 0 || height <= 0)
			return;
		const fill = parseColor(element.getAttribute('fill'));
		const color = parseColor(element.getAttribute('stroke'));
		const join = element.getAttribute('stroke-linejoin');
		rectangles.push({
			x,
			y,
			width,
			height,
			...(fill && { fill }),
			...(color &&
				strokeWidth > 0 && {
					stroke: {
						color,
						width: strokeWidth,
						cap: 0,
						join: join === 'round' ? 1 : join === 'bevel' ? 2 : 0,
						dash: [],
					},
				}),
		});
	}
	return rectangles.length ? rectangles : undefined;
}

/** Draw rectangles in the PDF page's point coordinates. */
export function paintShapeRectangles(
	page: PdfVectorPage,
	rectangles: readonly ShapeRectangle[],
	pageHeightPx: number,
	x: number,
	y: number,
	paint: PdfPathPaintOptions,
): void {
	const leftPx = twipsToPixels(signedTwipsFromPixels(x));
	const topPx = twipsToPixels(signedTwipsFromPixels(y));
	page.save();
	// Undo the scale before subtracting the original point offset. Doing both in one
	// matrix loses coordinate precision when a reader uses single-precision math.
	page.op('1.333333333333333 0 0 -1.333333333333333 0 0 cm');
	page.concat([1, 0, 0, 1, 0, -pageHeightPx * PT_PER_PX]);
	for (const rect of rectangles) {
		const { fill, stroke } = rect;
		const bounds: PdfPathRect = {
			rect: [
				wordPdfCoordinatePt(PT_PER_PX * (leftPx + rect.x)),
				wordPdfCoordinatePt(page.height - PT_PER_PX * (topPx + rect.y + rect.height)),
				wordPdfCoordinatePt(PT_PER_PX * rect.width),
				wordPdfCoordinatePt(PT_PER_PX * rect.height),
			],
		};
		page.save();
		paintPdfPath(
			page,
			bounds,
			{
				alpha: 1,
				evenOdd: true,
				...(fill && { fill }),
				...(stroke && { stroke: { ...stroke, width: PT_PER_PX * stroke.width } }),
			},
			paint,
		);
		page.restore();
	}
	page.restore();
}
