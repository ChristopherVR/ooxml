import type { PdfTextFont } from './pdf-drawing-font';
import { pathOperators, type PathSegment } from './pdf-path';
import type { ImageItem, PathItem } from './pdf-scene-model';
import type { Rgba } from './pdf-svg-style';
import type { PdfTextSpacing, PdfVectorPage } from './pdf-vector';

/** Paints an already parsed path in its local space. */
export function paintPdfPath(
	page: PdfVectorPage,
	segments: readonly PathSegment[],
	path: Pick<PathItem, 'alpha' | 'evenOdd' | 'fill' | 'shading' | 'stroke'>,
): void {
	const evenOdd = path.evenOdd ? '*' : '';
	if (path.shading && path.alpha * path.shading.opacity > 0) {
		page.save();
		const opacity = path.alpha * path.shading.opacity;
		if (opacity < 1) page.alpha(opacity, 1);
		for (const operator of pathOperators(segments)) page.op(operator);
		page.op(`W${evenOdd} n`);
		for (const matrix of path.shading.matrices) page.concat(matrix);
		page.paintShading(path.shading.shading);
		page.restore();
	}
	const fill = path.fill && path.alpha * path.fill.a > 0 ? path.fill : undefined;
	const stroke =
		path.stroke && path.stroke.width > 0 && path.alpha * path.stroke.color.a > 0
			? path.stroke
			: undefined;
	if (!fill && !stroke) return;
	const fillAlpha = fill ? path.alpha * fill.a : 1;
	const strokeAlpha = stroke ? path.alpha * stroke.color.a : 1;
	if (fillAlpha < 1 || strokeAlpha < 1) page.alpha(fillAlpha, strokeAlpha);
	if (fill) page.fillColor(fill.r, fill.g, fill.b);
	if (stroke) {
		const { color, width, cap, join, dash } = stroke;
		page.strokeColor(color.r, color.g, color.b);
		page.lineStyle(width, cap, join, dash);
	}
	for (const operator of pathOperators(segments)) page.op(operator);
	page.op(fill && stroke ? `B${evenOdd}` : fill ? `f${evenOdd}` : 'S');
}

export function paintPdfImage(
	page: PdfVectorPage,
	{
		width,
		height,
		alpha,
		x,
		y,
		image,
	}: Pick<ImageItem, 'width' | 'height' | 'alpha' | 'x' | 'y' | 'image'>,
): void {
	if (!(width > 0 && height > 0)) return;
	if (alpha < 1) page.alpha(alpha);
	page.concat([width, 0, 0, -height, x, y + height]);
	page.drawImage(image);
}

interface PdfPaintedText {
	font: PdfTextFont;
	text: string;
	size: number;
	x: number;
	baseline: number;
	width: number;
	color: Rgba;
	alpha: number;
	spacing: PdfTextSpacing;
	underline: boolean;
	strike: boolean;
	decorationThickness: number;
}

/** Writes a positioned, resolved font run and its decorations. */
export function paintPdfText(page: PdfVectorPage, run: PdfPaintedText): void {
	const { font, size, x, baseline, color, spacing } = run;
	page.fillColor(color.r, color.g, color.b);
	if (run.alpha < 1) page.alpha(run.alpha);
	if (font.kind === 'embedded') page.embeddedText(font.font, size, x, baseline, run.text, spacing);
	else page.text(font.baseFont, size, x, baseline, font.encoded, spacing);
	if (spacing.invisible) return;
	if (run.underline) {
		page.rect(x, baseline + size * 0.12, run.width, run.decorationThickness);
		page.op('f');
	}
	if (run.strike) {
		page.rect(x, baseline - size * 0.3, run.width, run.decorationThickness);
		page.op('f');
	}
}
