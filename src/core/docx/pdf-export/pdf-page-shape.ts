import { parsePath, pathOperators, type PathSegment } from '../../pdf/write/pdf-path';
import { childElements } from '../../pdf/write/pdf-svg-dom';
import { parseTransform, type Rgba } from '../../pdf/write/pdf-svg-style';
import type { PdfVectorPage } from '../../pdf/write/pdf-vector';
import { pxToTwips } from '../layout/units';
import type { DocxPdfPicture } from './pdf-pictures';
import { cssRgba } from './pdf-css-color';
import { inWordPdfPagePoints } from './pdf-units';

type PageShape = NonNullable<NonNullable<DocxPdfPicture['chart']>['pageShape']>;

/** Word drops fractional twips from the shape's position and extent independently. */
function drawingTwips(px: number): number {
	return Math.trunc(Math.round(px * 15 * 1e9) / 1e9);
}

/** The flat group paths that can be emitted in page space without SVG clipping or effects. */
interface PageGroupPath {
	segments: PathSegment[];
	x: number;
	y: number;
	fill: Rgba | null;
	stroke: Rgba | null;
	strokeWidth: number;
	cap: number;
	join: number;
}

function collectPageGroupPaths(svg: Element): PageGroupPath[] | undefined {
	const paths: PageGroupPath[] = [];
	const visit = (node: Element, x: number, y: number): boolean => {
		if (
			['filter', 'clip-path', 'mask', 'opacity', 'stroke-dasharray'].some((a) =>
				node.hasAttribute(a),
			)
		)
			return false;
		for (const [a, b, c, d, dx, dy] of parseTransform(node.getAttribute('transform'))) {
			if (a !== 1 || b !== 0 || c !== 0 || d !== 1) return false;
			x += dx;
			y += dy;
		}
		if (node.localName === 'g') return childElements(node).every((child) => visit(child, x, y));
		if (node.localName !== 'path') return false;
		const segments = parsePath(node.getAttribute('d') ?? '');
		if (
			segments?.[0]?.t !== 'M' ||
			segments.at(-1)?.t !== 'Z' ||
			segments.slice(1).some((segment) => segment.t === 'M')
		)
			return false;
		const fill = cssRgba(node.getAttribute('fill') ?? undefined);
		const stroke = cssRgba(node.getAttribute('stroke') ?? undefined);
		if ((fill && fill.a !== 1) || (stroke && stroke.a !== 1)) return false;
		const strokeWidth = Number(node.getAttribute('stroke-width')) * 0.75;
		if (!Number.isFinite(strokeWidth)) return false;
		const cap = node.getAttribute('stroke-linecap');
		const join = node.getAttribute('stroke-linejoin');
		paths.push({
			segments,
			x,
			y,
			fill,
			stroke,
			strokeWidth,
			cap: cap === 'round' ? 1 : cap === 'square' ? 2 : 0,
			join: join === 'miter' ? 0 : join === 'bevel' ? 2 : 1,
		});
		return true;
	};
	return childElements(svg).every((node) => visit(node, 0, 0)) && paths.length ? paths : undefined;
}

/** Writes closed paths in a floating Word group as absolute PDF paths, with a separate outline. */
export function paintPageGroup(
	page: PdfVectorPage,
	layoutHeight: number,
	svg: Element,
	x: number,
	y: number,
): boolean {
	const paths = collectPageGroupPaths(svg);
	if (!paths) return false;
	const xPt = drawingTwips(x) / 20;
	const yPt = drawingTwips(y) / 20;
	const contour = (pt: number) => Math.ceil(pt * 100 - 0.5 - 1e-8) / 100;
	inWordPdfPagePoints(page, layoutHeight, () => {
		for (const path of paths) {
			const pageX = (px: number) => contour(xPt + (path.x + px) * 0.75);
			const pageY = (px: number) => page.height - contour(yPt + (path.y + px) * 0.75);
			const operators = pathOperators(
				path.segments.map((segment): PathSegment => {
					if (segment.t === 'Z') return segment;
					const point = { x: pageX(segment.x), y: pageY(segment.y) };
					return segment.t === 'C'
						? {
								t: 'C',
								...point,
								x1: pageX(segment.x1),
								y1: pageY(segment.y1),
								x2: pageX(segment.x2),
								y2: pageY(segment.y2),
							}
						: { t: segment.t, ...point };
				}),
			).join('\n');
			if (path.fill) {
				const { r, g, b } = path.fill;
				page.withRgbPrecision(3, () => page.fillColor(r, g, b));
				page.op(`${operators}\nf*`);
			}
			if (path.stroke && path.strokeWidth > 0) {
				const { r, g, b } = path.stroke;
				page.withRgbPrecision(3, () => page.strokeColor(r, g, b));
				page.lineStyle(path.strokeWidth, path.cap, path.join);
				page.op(`${operators}\nS`);
			}
		}
	});
	return true;
}

/** Paints an axis-aligned shape directly in Word's PDF page coordinates. */
export function paintPageShape(
	page: PdfVectorPage,
	layoutHeight: number,
	extent: Pick<DocxPdfPicture, 'widthPx' | 'heightPx'>,
	shape: PageShape,
	x: number,
	y: number,
	inline = false,
): void {
	const stroke = cssRgba(shape.stroke);
	const fill = shape.kind === 'rect' ? cssRgba(shape.fill) : null;
	const positionTwips = inline || shape.legacyVml ? pxToTwips : drawingTwips;
	const xTwips = positionTwips(x);
	const yTwips = positionTwips(y);
	const pageY = (twips: number) => Number((page.height - twips / 20).toFixed(2));
	const extentTwips = shape.legacyVml ? pxToTwips : drawingTwips;
	const width = extentTwips(extent.widthPx);
	const height = extentTwips(extent.heightPx);
	const rect = () => page.rect(xTwips / 20, pageY(yTwips + height), width / 20, height / 20);
	inWordPdfPagePoints(page, layoutHeight, () => {
		if (fill && fill.a > 0) {
			if (fill.a < 1) page.alpha(fill.a, 1);
			page.withRgbPrecision(3, () => page.fillColor(fill.r, fill.g, fill.b));
			rect();
			page.op('f*');
		}
		if (!stroke || stroke.a === 0 || shape.strokeWidthPx <= 0) return;
		if (stroke.a < 1) page.alpha(1, stroke.a);
		page.withRgbPrecision(3, () => page.strokeColor(stroke.r, stroke.g, stroke.b));
		page.lineStyle(
			(shape.strokeWidthPx * 3) / 4,
			shape.lineCap === 'round' ? 1 : shape.lineCap === 'square' ? 2 : 0,
			(shape.strokeJoin ?? (inline ? 'round' : undefined)) === 'round'
				? 1
				: shape.strokeJoin === 'bevel'
					? 2
					: 0,
		);
		if (shape.kind === 'rect') rect();
		else {
			page.op(`${xTwips / 20} ${pageY(yTwips)} m`);
			page.op(`${(xTwips + width) / 20} ${pageY(yTwips + height)} l`);
		}
		page.op('S');
	});
}
